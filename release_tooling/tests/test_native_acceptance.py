"""Independent controls for the Linux private-JVM denial observations."""

import copy
import sys
import tempfile
import unittest
from pathlib import Path

from release_tooling.native_acceptance import STRICT_REPORT, verify_linux_jvm_denials
from release_tooling.portable_archive import make_archive
from release_tooling.portable_workbook_evidence import COMPARISON
from release_tooling.release_candidate import sha_file, write_json

CASES = {
    "strict-native": ("native", False, b"java.lang.IllegalCallerException"),
    "strict-field": ("field", False, b"java.lang.IllegalAccessException"),
    "late-allow-native": ("native", True, b""),
    "late-allow-field": ("field", True, b""),
}


@unittest.skipIf(sys.platform == "win32", "Linux archive fixtures require POSIX file modes")
class LinuxDeniedJvmTest(unittest.TestCase):
    def setUp(self):
        self.payload = Path(self.enterContext(tempfile.TemporaryDirectory()))
        archive = self.payload / "gridgrind-0.80.0-linux-arm64.tar.gz"
        with tempfile.TemporaryDirectory() as work:
            image = Path(work) / "gridgrind-0.80.0"
            java = image / "runtime/bin/java"
            java.parent.mkdir(parents=True)
            for directory in (image, image / "runtime", java.parent):
                directory.chmod(0o755)
            java.write_bytes(b"Approved Java fixture bytes")
            java.chmod(0o755)
            self.java_sha = sha_file(java)
            make_archive(image, archive)
        self.proof = {
            "identity": {"version": "0.80.0", "sourceCommit": "1" * 40, "runId": 5, "runAttempt": 2},
            "target": "linux-arm64",
            "stage": {"id": 42, "digest": "sha256:" + "3" * 64},
            "jarSha256": "sha256:" + "6" * 64,
            "host": {
                "system": "Ubuntu",
                "release": "26.04",
                "build": "fixture",
                "filesystem": "ext4",
                "machine": "arm64",
                "process": "arm64",
                "native": True,
            },
            "archive": {"path": archive.name, "size": archive.stat().st_size, "sha256": sha_file(archive)},
            "installer": {"path": "install-gridgrind-linux-arm64", "size": 100, "sha256": "sha256:" + "8" * 64},
        }
        root = "/native/home/.local/share/gridgrind/generations/0.80.0-" + sha_file(archive)[7:]
        self.runtime = root + "/runtime"
        comparison = self.payload / COMPARISON
        comparison.parent.mkdir(parents=True)
        write_json(
            comparison, {"binding": self.proof, "installation": {"root": root, "jarSha256": self.proof["jarSha256"]}}
        )
        self.folder = self.payload / "evidence/jvm-denial"
        self.folder.mkdir()
        self.report = {"formatVersion": 1, "binding": copy.deepcopy(self.proof), "controls": {}}
        for i, (name, (feature, allow, exception)) in enumerate(CASES.items(), 1):
            pid = 500 + i
            options = [
                "-Xms64m",
                "-Xmx512m",
                "-XX:ActiveProcessorCount=2",
                "--illegal-native-access=deny",
                "--illegal-final-field-mutation=deny",
            ]
            if allow:
                options += ["--illegal-native-access=allow", "--illegal-final-field-mutation=allow"]
            options.append(f"-Xlog:arguments=info,os=info:file=/native/strict-jvm/{name}.vm.log")
            logs = {
                "stdout": b"allowed\n" if allow else b"",
                "stderr": b"" if allow else b'Exception in thread "main" ' + exception + b"\n",
                "vm.log": "".join(
                    f"[0.001s][info][arguments] {line}\n"
                    for line in [
                        "VM Arguments:",
                        "jvm_args: " + " ".join(options) + " ",
                        f"java_command: StrictJvmProbe {feature}",
                        "java_class_path (initial): /native/assets/provider",
                        "Launcher Type: SUN_STANDARD",
                    ]
                ).encode()
                + (
                    "[0.001s][info][os] shared library load of " + self.runtime + "/lib/libjava.so was successful\n"
                    f"[0.002s][info][os] Initialized VM with process ID {pid}\n"
                ).encode(),
            }
            record = {
                "exitCode": 0 if allow else 1,
                "runtime": {"pid": pid, "executable": self.runtime + "/bin/java", "sha256": self.java_sha},
            }
            for ext, digest_key in (("stdout", "stdoutSha256"), ("stderr", "stderrSha256"), ("vm.log", "vmSha256")):
                path = self.folder / f"{name}.{ext}"
                path.write_bytes(logs[ext])
                record[digest_key] = sha_file(path)
            self.report["controls"][name] = record

    def verify(self):
        path = self.payload / STRICT_REPORT
        path.unlink(missing_ok=True)
        write_json(path, self.report)
        return verify_linux_jvm_denials(self.payload, self.proof)

    def test_exact_controls_and_files_return_without_a_suite_pass(self):
        names, controls = self.verify()
        self.assertEqual(set(controls), set(CASES))
        self.assertEqual(names, {path.relative_to(self.payload).as_posix() for path in self.folder.iterdir()})
        self.assertEqual(len(names), 13)

    def test_refuses_stale_input_missing_control_and_claimed_suite_status(self):
        original = copy.deepcopy(self.report)
        self.report["binding"]["identity"]["runAttempt"] = 1
        with self.assertRaisesRegex(ValueError, "another target or release input"):
            self.verify()
        self.report = copy.deepcopy(original)
        del self.report["controls"]["late-allow-field"]
        with self.assertRaisesRegex(ValueError, "contract fields"):
            self.verify()
        self.report = copy.deepcopy(original)
        self.report["suite"] = "A9"
        with self.assertRaisesRegex(ValueError, "contract fields"):
            self.verify()

    def test_refuses_hash_mismatches_and_wrong_denial_or_positive_control(self):
        stderr = self.folder / "strict-native.stderr"
        stderr.write_bytes(b"unrelated initialization failure")
        with self.assertRaisesRegex(ValueError, "output digest differs"):
            self.verify()
        original = self.report["controls"]["strict-native"]["stderrSha256"]
        self.report["controls"]["strict-native"]["stderrSha256"] = sha_file(stderr)
        with self.assertRaisesRegex(ValueError, "Independent JVM denial control failed: native"):
            self.verify()
        stderr.write_bytes(b'Exception in thread "main" java.lang.IllegalCallerException\n')
        self.report["controls"]["strict-native"]["stderrSha256"] = original
        stdout = self.folder / "late-allow-field.stdout"
        stdout.write_bytes(b"")
        self.report["controls"]["late-allow-field"]["stdoutSha256"] = sha_file(stdout)
        with self.assertRaisesRegex(ValueError, "Positive JVM control failed: field"):
            self.verify()

    def test_refuses_rehashed_trace_with_weakened_flags_or_unbound_process(self):
        trace = self.folder / "strict-native.vm.log"
        original = trace.read_bytes()
        changes = (
            (b"--illegal-native-access=deny", b"--illegal-native-access=allow", "invocation differs"),
            (b"process ID 501", b"process ID 599", "does not bind the measured process"),
            (self.runtime.encode(), b"/unrelated/runtime", "does not bind the measured process"),
        )
        for old, new, expected in changes:
            with self.subTest(expected=expected, changed=new):
                self.assertIn(old, original)
                trace.write_bytes(original.replace(old, new))
                self.report["controls"]["strict-native"]["vmSha256"] = sha_file(trace)
                with self.assertRaisesRegex(ValueError, expected):
                    self.verify()

    def test_refuses_mismeasured_runtime_and_non_integer_exit(self):
        record = self.report["controls"]["strict-field"]
        record["exitCode"] = True
        with self.assertRaisesRegex(ValueError, "Unexpected JVM denial exit: strict-field"):
            self.verify()
        record["exitCode"] = 1
        record["runtime"]["sha256"] = "sha256:" + "1" * 64
        with self.assertRaisesRegex(ValueError, "packaged Java executable"):
            self.verify()


if __name__ == "__main__":
    unittest.main()
