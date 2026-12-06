"""Check that the Windows native qualification controls recognize their intended refusal."""

import hashlib
import io
import json
import subprocess
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from release_tooling import qualify_windows_workbooks as qualification


class WindowsQualificationControlsTest(unittest.TestCase):
    def setUp(self):
        self.enterContext(redirect_stdout(io.StringIO()))
        self.scratch = Path(self.enterContext(tempfile.TemporaryDirectory()))

    def test_workbook_requires_observed_pass_and_refuses_empty_or_skipped_runs(self):
        ran = b"=== RUN   TestSealedWorkbook\r\n"
        passed = b"--- PASS: TestSealedWorkbook (12.31s)\r\n"
        qualification.require_workbook_pass(ran + passed + b"PASS\r\n")
        for transcript in (
            b"testing: warning: no tests to run\nPASS\n",
            ran + b"--- SKIP: TestSealedWorkbook (0.00s)\nPASS\n",
            ran + passed + b"    --- SKIP: TestSealedWorkbook/marked-archive-provenance (0.00s)\nPASS\n",
            ran + b"--- PASS: TestSealedWorkbookDifferent (0.00s)\nPASS\n",
            passed + b"PASS\n",
        ):
            with self.subTest(transcript=transcript):
                with self.assertRaisesRegex(ValueError, "must run and pass TestSealedWorkbook without skips"):
                    qualification.require_workbook_pass(transcript)

    def test_signature_control_requires_the_unsigned_diagnostic(self):
        installer = self.scratch / "installer.exe"
        installer.write_bytes(b"fixture")
        command = ["native-signature-check"]
        cases = (
            (1, "Authenticode status NotSigned", True),
            (0, "", False),
            (1, "Failed to open image", False),
        )
        for index, (code, stderr, passed) in enumerate(cases):
            with self.subTest(status=code, stderr=stderr):
                trial = self.scratch / str(index)
                trial.mkdir()
                rejected = subprocess.CompletedProcess(command, code, "", stderr)
                with (
                    patch.object(qualification, "run_observed", return_value=b"signature transcript") as observed,
                    patch.object(qualification.subprocess, "run", return_value=rejected) as run,
                ):
                    if passed:
                        self.assertEqual(
                            qualification.verify_signatures(self.scratch / "runtime", installer, trial),
                            b"signature transcript",
                        )
                        self.assertEqual(observed.call_args.args[0][-1], self.scratch / "runtime")
                        unsigned_runtime = run.call_args.args[0][-1]
                        self.assertEqual(unsigned_runtime.parent, trial)
                        self.assertEqual((unsigned_runtime / "installer.exe").read_bytes(), b"fixture")
                    else:
                        with self.assertRaisesRegex(ValueError, "did not reject the unsigned control"):
                            qualification.verify_signatures(self.scratch / "runtime", installer, trial)

    def test_windows_powershell_rebuilds_its_module_search_path_for_both_checks(self):
        installer = self.scratch / "installer.exe"
        installer.write_bytes(b"fixture")
        expected = {"PATH": r"C:\Windows\System32", "SYSTEMROOT": r"C:\Windows"}
        inherited = {**expected, "pSmOdUlEpAtH": r"C:\Program Files\PowerShell\7\Modules"}
        rejected = subprocess.CompletedProcess(["powershell.exe"], 1, "", "Authenticode status NotSigned")
        with (
            patch.dict(qualification.os.environ, inherited, clear=True),
            patch.object(qualification, "run_observed", return_value=b"signature transcript") as observed,
            patch.object(qualification.subprocess, "run", return_value=rejected) as control,
        ):
            parent = dict(qualification.os.environ)
            qualification.verify_signatures(self.scratch / "runtime", installer, self.scratch)
            for invocation in (observed, control):
                self.assertEqual(invocation.call_args.args[0][0], "powershell.exe")
                self.assertEqual(invocation.call_args.kwargs.get("env"), expected)
            self.assertEqual(dict(qualification.os.environ), parent)

    def test_microsoft_dll_control_requires_packager_policy_refusal_and_cleans_up(self):
        vendor = self.scratch / "vendor"
        vendor.mkdir()
        jre = "pinned-liberica.zip"
        with zipfile.ZipFile(vendor / jre, "w") as archive:
            archive.writestr("jre/bin/vcruntime140.dll", b"fixture CRT bytes")
        package = self.scratch / "gridgrind-0.1.0"
        injected = package / "runtime/bin/vcruntime140.dll"
        injected.parent.mkdir(parents=True)
        output = self.scratch / "refused.zip"

        def refuse(actual, archive):
            self.assertEqual((actual, archive), (package, output))
            self.assertEqual(injected.read_bytes(), b"fixture CRT bytes")
            raise ValueError("Microsoft runtime DLL must come from the system directory: runtime/bin/vcruntime140.dll")

        with patch.object(qualification, "runtime_assets", return_value=(SimpleNamespace(name=jre), None, None)):
            with patch.object(qualification, "pack", side_effect=refuse):
                qualification.verify_microsoft_dll_refusal("windows-arm64", vendor, package, output)
            self.assertFalse(injected.exists())
            with (
                patch.object(qualification, "pack"),
                self.assertRaisesRegex(ValueError, "accepted the injected app-local"),
            ):
                qualification.verify_microsoft_dll_refusal("windows-arm64", vendor, package, output)
            self.assertFalse(injected.exists())

    def test_desktop_kit_requires_matching_gated_release_input(self):
        archive = self.scratch / "gridgrind-0.80.0-windows-arm64.zip"
        installer = self.scratch / "install-gridgrind-windows-arm64.exe"
        archive.write_bytes(b"fixture archive")
        installer.write_bytes(b"fixture installer")
        revision = "a" * 40
        jar_sha = "b" * 64
        received = {
            "identity": {"version": "0.80.0", "sourceCommit": revision, "runId": 22, "runAttempt": 1},
            "jar": {"sha256": "sha256:" + jar_sha},
            "stage": {"id": 218, "digest": "sha256:" + "c" * 64},
        }
        verified = {
            "version": "0.80.0",
            "target": "windows-arm64",
            "jarSha256": jar_sha,
            "archiveBytes": archive.stat().st_size,
            "archiveSha256": hashlib.sha256(archive.read_bytes()).hexdigest(),
            "installer": {
                "name": installer.name,
                "bytes": installer.stat().st_size,
                "sha256": hashlib.sha256(installer.read_bytes()).hexdigest(),
            },
        }
        rejected = self.scratch / "rejected"
        with patch.object(qualification, "packager_commit", return_value=revision):
            for mismatch in ({"version": "0.0.0-dev"}, {"jarSha256": "d" * 64}, {"target": "macos-arm64"}):
                with self.subTest(mismatch=mismatch):
                    with self.assertRaisesRegex(ValueError, "differs from its retained release inputs"):
                        qualification.retain_desktop_kit(rejected, archive, installer, verified | mismatch, received)
                    self.assertFalse(rejected.exists())
            output = self.scratch / "approved"
            qualification.retain_desktop_kit(output, archive, installer, verified, received)
        manifest = json.loads((output / "desktop-kit.json").read_bytes())
        self.assertEqual(manifest["releaseIdentity"], received["identity"])
        self.assertEqual(manifest["retainedJar"], received["stage"])
        self.assertEqual((output / archive.name).read_bytes(), archive.read_bytes())
        self.assertEqual((output / installer.name).read_bytes(), installer.read_bytes())

    def test_retains_verified_source_sbom_and_bound_transcripts(self):
        vendor = self.scratch / "vendor"
        vendor.mkdir()
        material = {"source.tar.gz": b"source fixture", "runtime.sbom.json": b'{"name":"runtime fixture"}'}
        assets = []
        for name, contents in material.items():
            (vendor / name).write_bytes(contents)
            assets.append(SimpleNamespace(name=name, bytes=len(contents), sha256=hashlib.sha256(contents).hexdigest()))
        signatures, workbook = b"certificate transcript\n", b"workbook transcript\n"
        package = {"archiveSha256": "a" * 64}
        output = self.scratch / "evidence"
        with patch.object(qualification, "runtime_assets", return_value=(None, *assets)):
            qualification.retain_runtime_evidence(
                output, "windows-arm64", vendor, package, signatures, workbook, "refused"
            )
            record = json.loads((output / "runtime-qualification.json").read_bytes())
            expected = {**material, "authenticode.log": signatures, "workbook.log": workbook}
            self.assertEqual(record["package"], package)
            self.assertEqual(
                record["files"],
                [
                    {"name": name, "bytes": len(contents), "sha256": hashlib.sha256(contents).hexdigest()}
                    for name, contents in expected.items()
                ],
            )
            for name, contents in expected.items():
                self.assertEqual((output / name).read_bytes(), contents)

            changed = self.scratch / "changed-source"
            original = material["source.tar.gz"]
            (vendor / "source.tar.gz").write_bytes(b"X" + original[1:])
            with self.assertRaisesRegex(ValueError, "SHA-256"):
                qualification.retain_runtime_evidence(
                    changed, "windows-arm64", vendor, package, signatures, workbook, "refused"
                )
            self.assertFalse(changed.exists())


if __name__ == "__main__":
    unittest.main()
