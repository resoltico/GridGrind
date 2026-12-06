import hashlib
import struct
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from release_tooling import liberica_inputs


def fixed_file_version(minor, build):
    return b"MZ" + struct.pack("<13I", 0xFEEF04BD, 0x00010000, 14 << 16 | minor, build << 16, *([0] * 9))


def pinned_asset(path):
    data = path.read_bytes()
    return liberica_inputs.Asset(path.name, len(data), hashlib.sha256(data).hexdigest(), "")


class LibericaInputsTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.vendor = self.root / "vendor"
        self.vendor.mkdir()
        self.work = self.root / "work"
        self.destination = self.root / "runtime"
        self.version = "27.0.1.1+5"
        self.archive = self.vendor / "vendor.zip"
        self.source = self.vendor / "source.tar.gz"
        self.sbom = self.vendor / "source.zip.json"
        self.source.write_bytes(b"corresponding source fixture")
        self.sbom.write_bytes(b"vendor SBOM fixture")

    def snapshot(self, extra=None, *, alter_sbom=False):
        root = "jre-27.0.1.1"
        with zipfile.ZipFile(self.archive, "x") as archive:
            archive.writestr(root + "/", b"")
            archive.writestr(root + "/bin/java.exe", b"unchanged native payload fixture")
            archive.writestr(root + "/bin/msvcp140.dll", fixed_file_version(40, 1000))
            archive.writestr(root + "/bin/vcruntime140.dll", fixed_file_version(43, 2000))
            archive.writestr(root + "/bin/api-ms-win-crt-runtime-l1-1-0.dll", b"system-owned forwarder fixture")
            archive.writestr(
                root + "/release",
                f'JAVA_RUNTIME_VERSION="{self.version}"\nOS_NAME="Windows"\nOS_ARCH="aarch64"\nMODULES="java.base"\n',
            )
            if extra is not None:
                archive.writestr(root + "/" + extra, b"extra entry fixture")
        assets = tuple(pinned_asset(path) for path in (self.archive, self.source, self.sbom))
        if alter_sbom:
            self.sbom.write_bytes(b"x" * assets[-1].bytes)
        with patch.object(liberica_inputs, "_assets", return_value=(self.version, assets)):
            return liberica_inputs.snapshot_runtime("windows-arm64", self.vendor, self.work, self.destination)

    def test_strips_microsoft_components_and_derives_floor_from_their_versions(self):
        result = self.snapshot()
        self.assertEqual("14.43.2000.0", result["crtMinimum"])
        self.assertEqual(
            [("java.exe", b"unchanged native payload fixture")],
            [(path.name, path.read_bytes()) for path in (self.destination / "bin").iterdir()],
        )
        self.assertEqual(self.source.read_bytes(), (self.work / result["sourceName"]).read_bytes())
        self.assertEqual(self.sbom.read_bytes(), (self.work / result["sbomName"]).read_bytes())

    def test_bad_sbom_is_refused_before_runtime_extraction(self):
        with self.assertRaisesRegex(ValueError, "SHA-256 differs"):
            self.snapshot(alter_sbom=True)
        self.assertFalse(self.destination.exists())

    def test_case_alias_is_refused_during_vendor_intake(self):
        with self.assertRaisesRegex(ValueError, "Duplicate Liberica JRE entry"):
            self.snapshot("bin/JAVA.exe")

    def test_devices_are_refused_during_vendor_intake(self):
        with self.assertRaisesRegex(ValueError, "Unsupported Liberica JRE entry"):
            self.snapshot("CON.dll")
