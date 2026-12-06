"""Check Windows CRT evidence with independent synthetic files and observations."""

import hashlib
import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from release_tooling import windows_redist_preflight as redist


class WindowsRedistPreflightTest(unittest.TestCase):
    def setUp(self):
        root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.archive = root / "candidate.zip"
        self.evidence = root / "observation.jsonl"
        self.version = "1.2.3"
        self.boundary = f"gridgrind-{self.version}/runtime/bin/"

    def build(self, architecture, additions=None, replacements=None, observations=None):
        files = {"msvcp140.dll": "MSVCP_DLL", "vcruntime140.dll": "MSVCR_DLL"}
        if architecture == "x64":
            files.update(
                {
                    "vcruntime140_1.dll": "VCRUNTIME_1_DLL",
                    "api-ms-win-core-console-l1-1-0.dll": "UCRT_DLL_DIR",
                    "api-ms-win-crt-runtime-l1-1-0.dll": "UCRT_DLL_DIR",
                    "ucrtbase.dll": "UCRT_DLL_DIR",
                }
            )
        rows = []
        with zipfile.ZipFile(self.archive, "w") as archive:
            for name, role in files.items():
                contents = name.encode("ascii") + b" candidate fixture"
                actual = (replacements or {}).get(name, contents)
                if actual is not None:
                    archive.writestr(self.boundary + name, actual)
                if role == "UCRT_DLL_DIR":
                    directory = rf"C:\Windows Kits\10\redist\ucrt\dlls\{architecture}"
                    version = "10.0.10240.16384"
                else:
                    directory = rf"C:\VS\VC\Redist\MSVC\14.52.37025\{architecture}\Microsoft.VC145.CRT"
                    version = "14.52.37029.0"
                rows.append(
                    {
                        "inputRole": role,
                        "inputPath": f"{directory}\\{name}",
                        "runtimePath": "bin/" + name,
                        "sha256": hashlib.sha256(contents).hexdigest(),
                        "fileVersion": version,
                        "authenticodeStatus": "Valid",
                        "signatureType": "Authenticode",
                        "certificateSubject": "CN=Microsoft Windows Software Compatibility Publisher, O=Microsoft Corporation",
                        "certificateThumbprint": "a" * 40,
                    }
                )
            archive.writestr(self.boundary + "java.dll", b"OpenJDK fixture outside the Microsoft CRT suite")
            for name, value in (additions or {}).items():
                archive.writestr(name, value)
        if observations is not None:
            observations(rows)
        self.evidence.write_text("".join(json.dumps(row) + "\n" for row in rows), encoding="utf-8")
        return rows

    @staticmethod
    def digest(path):
        return hashlib.sha256(path.read_bytes()).hexdigest()

    def verify(self, arch="x64", archive_sha=None, evidence_sha=None):
        return redist.preflight(
            "windows-" + arch,
            self.version,
            "14.44.35207",
            self.archive,
            archive_sha or self.digest(self.archive),
            self.evidence,
            evidence_sha or self.digest(self.evidence),
        )

    def test_exact_native_observations_are_bound_for_both_architectures(self):
        for arch in ("x64", "arm64"):
            with self.subTest(arch=arch):
                rows = self.build(arch)
                report = self.verify(arch)
                self.assertEqual(report["files"], sorted(rows, key=lambda row: row["runtimePath"]))
                self.assertEqual(report["archiveSha256"], self.digest(self.archive))
                self.assertEqual(report["runnerEvidenceSha256"], self.digest(self.evidence))
                self.assertEqual(report["redistributionApproval"], "not-evaluated")

    def test_refuses_untrusted_inputs_and_resigned_package_substitution(self):
        name = "vcruntime140.dll"
        self.build("x64", replacements={name: b"new packaged bytes"})
        with self.assertRaisesRegex(ValueError, "Packaged CRT SHA-256 differs"):
            self.verify()
        self.build("x64", replacements={name: None})
        with self.assertRaisesRegex(ValueError, "ZIP omits a CRT file"):
            self.verify()
        self.build("x64")
        with self.assertRaisesRegex(ValueError, "differs from the trusted runner observation"):
            self.verify(evidence_sha="f" * 64)
        with self.assertRaisesRegex(ValueError, "input length or SHA-256 differs"):
            self.verify(archive_sha="f" * 64)

    def test_unrecorded_api_set_refused_even_outside_runtime_directory(self):
        self.build("x64", additions={"gridgrind-1.2.3/bin/api-ms-win-core-file-l1-1-0.dll": b"other API set"})
        with self.assertRaisesRegex(ValueError, "misplaced.*api-ms-win-core-file"):
            self.verify()

    def test_older_microsoft_desktop_framework_does_not_match_toolset(self):
        # Native version resource in the Microsoft VCLibs Desktop APPX observed on both architectures.
        self.build("arm64", observations=lambda rows: rows[0].update(fileVersion="14.39.33321.0"))
        with self.assertRaisesRegex(ValueError, "older than the selected MSVC toolset"):
            self.verify("arm64")

    def test_invalid_signature_origin_and_rights_assertion_refused(self):
        self.build("x64", observations=lambda rows: rows[0].update(authenticodeStatus="NotSigned"))
        with self.assertRaisesRegex(ValueError, "valid Microsoft signature"):
            self.verify()
        self.build("x64", observations=lambda rows: rows[0].update(inputPath=r"C:\Windows\System32\msvcp140.dll"))
        with self.assertRaisesRegex(ValueError, "Visual Studio REDIST CRT directory"):
            self.verify()
        self.build("x64", observations=lambda rows: rows[0].update(redistributionApproval="granted"))
        with self.assertRaisesRegex(ValueError, "one native Microsoft CRT observation"):
            self.verify()


if __name__ == "__main__":
    unittest.main()
