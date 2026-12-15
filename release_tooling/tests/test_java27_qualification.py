"""Verify that qualification trials cannot publish into prepared inputs."""

import hashlib
import json
import os
import signal
import subprocess
import sys
import tempfile
import time
import unittest
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from release_tooling import java27_qualification as qualification


class TrialWorkspaceTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name).resolve()
        self.fixtures = self.root / "fixtures"
        qualification.prepare(self.fixtures)
        self.marker = self.fixtures / qualification.STREAM_OUTPUT
        self.marker.write_bytes(b"pre-existing synthetic workbook marker\n")
        self.original = self.input_contents()
        self.jar = self.root / "application.jar"
        self.jar.touch()

    def input_contents(self):
        return {file.name: file.read_bytes() for file in self.fixtures.iterdir()}

    def options(self, label):
        return SimpleNamespace(
            fixtures=self.fixtures,
            output=self.root / label,
            jars=[("candidate", self.jar)],
            java=Path("/java"),
            cache=None,
            repeats=1,
        )

    def simulate(self, command, root, env, failure=None):
        self.assertNotEqual(root, self.fixtures)
        self.assertFalse(root.is_relative_to(self.fixtures))
        self.assertTrue(root.is_dir())
        if "-version" in command:
            return subprocess.CompletedProcess(command, 0, b"", b"Java 27")
        if "--request" not in command:
            payload = {"version": "control"}
        else:
            name = command[command.index("--request") + 1]
            workload = name.removesuffix(".json")
            backend = qualification.WORKLOADS[workload][1]
            payload = (
                {"valid": True}
                if backend is None
                else {"status": "SUCCEEDED", "evidence": {"admission": {"executionStrategy": {"backend": backend}}}}
            )
            if workload == "stream":
                output = root / qualification.STREAM_OUTPUT
                plan = json.loads((root / name).read_bytes())
                grant = json.loads((root / "stream-grant.json").read_bytes())
                self.assertEqual("REJECT", plan["persistence"]["ifExists"])
                self.assertEqual(qualification.STREAM_OUTPUT, grant["publicationAuthority"]["path"])
                self.assertFalse(output.exists())
                payload["publicationPath"] = str(output)
                with zipfile.ZipFile(output, "x") as archive:
                    archive.writestr("xl/worksheets/sheet1.xml", self.sheet)
                if isinstance(failure, BaseException):
                    raise failure
                if failure == "nonzero":
                    return subprocess.CompletedProcess(command, 1, b"", b"failed")
        rss = b"123 maximum resident set size\nMaximum resident set size (kbytes): 123\n"
        return subprocess.CompletedProcess(command, 0, json.dumps(payload).encode(), rss)

    sheet = b"<row />" * 1203

    def measure(self, options, failure=None):
        with patch.object(
            qualification,
            "run_process",
            side_effect=lambda command, root, env, termination: self.simulate(command, root, env, failure),
        ):
            qualification.measure(options)

    def test_existing_workbook_stays_unchanged_and_trial_records_streamed_output(self):
        options = self.options("success")
        self.measure(options)
        report = json.loads((options.output / "measurement.json").read_bytes())
        streamed = report["trials"]["candidate"]["stream"][0]
        self.assertEqual("STREAMING_WRITE", streamed["backend"])
        self.assertEqual(
            {"xl/worksheets/sheet1.xml": hashlib.sha256(self.sheet).hexdigest()}, streamed["workbookParts"]
        )
        self.assertEqual(self.original, self.input_contents())
        self.assertFalse(list(options.output.glob("trial-*")))

    def test_failed_or_interrupted_trials_clean_only_their_own_directory(self):
        cases = [
            ("failed", "nonzero", subprocess.CalledProcessError),
            ("timeout", subprocess.TimeoutExpired(["/java"], 90), subprocess.TimeoutExpired),
            ("interrupt", KeyboardInterrupt(), KeyboardInterrupt),
        ]
        for label, failure, error in cases:
            with self.subTest(label=label):
                options = self.options(label)
                with self.assertRaises(error):
                    self.measure(options, failure)
                self.assertEqual(self.original, self.input_contents())
                self.assertFalse(list(options.output.glob("trial-*")))
                self.assertFalse((options.output / "measurement.json").exists())

    @unittest.skipIf(sys.platform == "win32", "trial evidence fixture uses POSIX paths and line endings")
    def test_replacing_the_caller_jar_between_trials_keeps_executing_frozen_bytes(self):
        original = b"first synthetic jar"
        self.jar.write_bytes(original)
        selected = []

        def observe(command, root, env, termination):
            if "-jar" in command:
                path = Path(command[command.index("-jar") + 1])
                self.assertNotEqual(path, self.jar)
                selected.append(path.read_bytes())
                if len(selected) == 1:
                    replacement = self.root / "replacement.jar"
                    replacement.write_bytes(b"different synthetic jar")
                    replacement.replace(self.jar)
            return self.simulate(command, root, env)

        options = self.options("jar-replacement")
        options.repeats = 2
        with patch.object(qualification, "run_process", side_effect=observe):
            qualification.measure(options)
        report = json.loads((options.output / "measurement.json").read_bytes())
        self.assertEqual(len(selected), 3 * len(qualification.WORKLOADS))
        self.assertEqual(set(selected), {original})
        self.assertEqual(report["jars"], {"candidate": hashlib.sha256(original).hexdigest()})
        self.assertEqual(self.jar.read_bytes(), b"different synthetic jar")
        self.assertFalse(list(options.output.glob("artifacts-*")))

    @unittest.skipIf(sys.platform == "win32", "trial evidence fixture uses POSIX paths and line endings")
    def test_aot_preserves_recorded_paths_and_reports_the_cache_identity(self):
        options = self.options("aot")
        options.jars = [("off", self.jar), ("aot", self.jar)]
        options.cache = self.root / "trained.aot"
        options.cache.write_bytes(b"synthetic cache")
        expected_digest = qualification.checksum(options.cache)

        def observe(command, root, env, termination):
            if "-jar" in command:
                self.assertEqual(Path(command[command.index("-jar") + 1]), self.jar)
            if "-XX:AOTMode=required" in command:
                self.assertIn(f"-XX:AOTCache={options.cache}", command)
            return self.simulate(command, root, env)

        with patch.object(qualification, "run_process", side_effect=observe):
            qualification.measure(options)
        report = json.loads((options.output / "measurement.json").read_bytes())
        self.assertEqual(report["aotCache"], {"path": str(options.cache), "sha256": expected_digest})

    def test_aot_rejects_changed_jar_or_cache_during_a_trial(self):
        for changed in ("jar", "cache"):
            with self.subTest(changed=changed):
                options = self.options("changing-" + changed)
                options.jars = [("off", self.jar), ("aot", self.jar)]
                options.cache = self.root / "trained.aot"
                options.cache.write_bytes(b"synthetic cache")

                def mutate(command, root, env, termination):
                    if "-XX:AOTMode=required" in command:
                        target = self.jar if changed == "jar" else options.cache
                        target.write_bytes(b"changed artifact")
                    return self.simulate(command, root, env)

                with patch.object(qualification, "run_process", side_effect=mutate):
                    with self.assertRaisesRegex(ValueError, "AOT comparison input changed"):
                        qualification.measure(options)
                self.assertFalse((options.output / "measurement.json").exists())
                self.assertFalse(list(options.output.glob("trial-*")))

    @unittest.skipUnless(os.name == "posix" and Path("/usr/bin/time").is_file(), "requires the POSIX timing process")
    def test_sigterm_reaps_the_timing_wrapper_and_worker_before_removing_the_trial(self):
        witness = self.root / "worker.json"
        java = self.root / "synthetic-java"
        java.write_text(f"""#!{sys.executable}
import json
import os
from pathlib import Path
import sys
import time
if sys.argv[1:] == ['-version']:
    sys.exit(0)
witness = Path({str(witness)!r})
pending = witness.with_suffix('.pending')
pending.write_text(json.dumps({{'pid':os.getpid(), 'group':os.getpgrp(), 'trial':os.getcwd()}}))
pending.replace(witness)
time.sleep(60)
""")
        java.chmod(0o700)
        report = self.root / "terminated"
        command = [
            sys.executable,
            "-B",
            "-m",
            "release_tooling.java27_qualification",
            "measure",
            str(self.fixtures),
            str(report),
            str(java),
            "--jar",
            "candidate",
            str(self.jar),
            "--repeats",
            "1",
        ]
        with subprocess.Popen(command, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE) as runner:
            worker = None
            try:
                deadline = time.monotonic() + 10
                while not witness.is_file() and runner.poll() is None and time.monotonic() < deadline:
                    time.sleep(0.01)
                self.assertTrue(witness.is_file(), "worker failed to start")
                worker = json.loads(witness.read_bytes())
                self.assertEqual(Path(worker["trial"]).parent, report)
                self.assertNotEqual(worker["pid"], worker["group"])
                runner.send_signal(signal.SIGTERM)
                _, errors = runner.communicate(timeout=10)
                self.assertEqual(-signal.SIGTERM, runner.returncode, errors)
                with self.assertRaises(ProcessLookupError):
                    os.kill(worker["pid"], 0)
                with self.assertRaises(ProcessLookupError):
                    os.killpg(worker["group"], 0)
                self.assertFalse(list(report.glob("trial-*")))
                self.assertFalse(list(report.glob("artifacts-*")))
                self.assertFalse((report / "measurement.json").exists())
                self.assertEqual(self.original, self.input_contents())
            finally:
                if worker is not None:
                    try:
                        os.killpg(worker["group"], signal.SIGKILL)
                    except ProcessLookupError:
                        pass
                if runner.poll() is None:
                    runner.kill()
                    runner.wait()

    def test_rejects_an_unsafe_publication_even_if_listed_under_a_valid_hash(self):
        plan = self.fixtures / "stream.json"
        request = json.loads(plan.read_bytes())
        request["persistence"].update(path=str(self.marker), ifExists="REPLACE")
        qualification.write_json(plan, request)
        manifest_path = self.fixtures / "inputs.json"
        manifest = json.loads(manifest_path.read_bytes())
        manifest[plan.name] = qualification.checksum(plan)
        qualification.write_json(manifest_path, manifest)
        prepared = self.input_contents()
        options = self.options("unsafe")
        with self.assertRaisesRegex(ValueError, "private create-only output"):
            qualification.measure(options)
        self.assertEqual(prepared, self.input_contents())
        self.assertFalse(options.output.exists())

    def test_rejects_a_report_inside_the_fixture_directory_before_writing(self):
        options = self.options("unused")
        options.output = self.fixtures / "report"
        with self.assertRaisesRegex(ValueError, "outside the prepared inputs"):
            qualification.measure(options)
        self.assertEqual(self.original, self.input_contents())
