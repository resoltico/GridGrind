"""Check the installer image produced by the portable build."""

import platform
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

from release_tooling.installer_build import compile_installer


@unittest.skipUnless(
    platform.system() == "Darwin" and platform.machine() == "arm64" and shutil.which("go"),
    "Requires native macOS and the pinned Go toolchain",
)
class InstallerSignatureTest(unittest.TestCase):
    def test_macos_signature_identifies_the_installer(self):
        target = "macos-arm64"
        facts = {
            "version": "0.91.0",
            "archiveBytes": 1,
            "archiveSha256": "a" * 64,
            "jarSha256": "b" * 64,
        }
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "build-output"
            compile_installer(target, facts, output)
            detail = subprocess.run(
                ["/usr/bin/codesign", "-dv", output], check=True, capture_output=True, text=True, timeout=30
            ).stderr
            self.assertIn(f"Identifier=install-gridgrind-{target}", detail.splitlines())
            subprocess.run(["/usr/bin/codesign", "--verify", "--strict", output], check=True, timeout=30)
