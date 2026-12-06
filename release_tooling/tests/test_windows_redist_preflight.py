"""Prove the app-local Microsoft runtime refusal across archive positions and case."""

import tempfile
import unittest
import zipfile
from pathlib import Path

from release_tooling.windows_redist_preflight import check_archive


class WindowsRedistPreflightTest(unittest.TestCase):
    def test_rejects_microsoft_runtime_members(self):
        for path in (
            "gridgrind-1.0.0/runtime/bin/VCRUNTIME140.dll",
            "gridgrind-1.0.0/runtime/bin/server/msvcp140.DLL",
            "gridgrind-1.0.0/lib/ucrtbase.dll",
            "gridgrind-1.0.0/runtime/bin/api-ms-win-crt-runtime-l1-1-0.dll",
        ):
            with self.subTest(path=path), tempfile.TemporaryDirectory() as work:
                archive = Path(work) / "windows.zip"
                with zipfile.ZipFile(archive, "w") as package:
                    package.writestr(path, b"fixture")
                with self.assertRaisesRegex(
                    ValueError, "Microsoft runtime DLL must come from the Windows system directory"
                ):
                    check_archive(archive)

    def test_accepts_jre_dlls_and_unrelated_runtime_notices(self):
        with tempfile.TemporaryDirectory() as work:
            archive = Path(work) / "windows.zip"
            with zipfile.ZipFile(archive, "w") as package:
                package.writestr("gridgrind-1.0.0/runtime/bin/server/jvm.dll", b"fixture")
                package.writestr("gridgrind-1.0.0/runtime/legal/java.base/msvcp140.dll.txt", b"notice")
            check_archive(archive)
