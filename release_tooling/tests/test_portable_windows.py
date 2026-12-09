"""Exercise Windows packaging and independent reconstruction from verified inputs."""

import hashlib
import json
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from release_tooling import portable_pair
from release_tooling import portable_windows as windows


class WindowsPackageTest(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.version = "1.2.3"
        self.target = "windows-arm64"
        self.jar = self.root / "gridgrind.jar"
        with zipfile.ZipFile(self.jar, "w") as archive:
            archive.writestr("META-INF/MANIFEST.MF", f"Implementation-Version: {self.version}\n")
            for name in ("LICENSE", "NOTICE", "PROJECT-NOTICE.md"):
                archive.writestr("licenses/" + name, f"GridGrind fixture {name}")
        self.jar_sha = self.hash(self.jar)
        self.vendor = self.root / "vendor"
        self.vendor.mkdir()
        self.source = "liberica-source.tar.gz"
        self.sbom = "liberica-windows-aarch64.zip.json"
        (self.vendor / self.source).write_bytes(b"corresponding source fixture")
        (self.vendor / self.sbom).write_bytes(b"SBOM fixture")
        self.runtime = self.root / "runtime"
        files = {
            "release": 'OS_NAME="Windows"\nOS_ARCH="aarch64"\nJAVA_RUNTIME_VERSION="27-fixture"\n',
            "bin/java.exe": "java fixture",
            "bin/server/jvm.dll": "JVM fixture",
            "conf/Zulu": "uppercase directory-order witness",
            "conf/alpha": "lowercase directory-order witness",
            "legal/java.base/LICENSE": "vendor license fixture",
            "legal/java.base/ADDITIONAL_LICENSE_INFO": "vendor notice fixture",
            "legal/java.base/ASSEMBLY_EXCEPTION": "vendor exception fixture",
        }
        for name, value in files.items():
            path = self.runtime / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(value.encode())
        self.enterContext(patch.object(windows, "go_tool", return_value=(["go"], {})))
        self.builder = self.enterContext(patch.object(windows, "win_build", side_effect=self.fake_build))
        self.vendor_snapshot = self.enterContext(
            patch.object(windows.liberica_inputs, "snapshot_runtime", side_effect=self.snapshot_fixture)
        )
        self.transport = self.enterContext(patch.object(windows, "verify_transport"))

    @staticmethod
    def hash(path):
        return hashlib.sha256(path.read_bytes()).hexdigest()

    @staticmethod
    def fake_build(_tool, target, output, source, *flags):
        output.write_bytes(json.dumps([target, source, *flags]).encode())

    def snapshot_fixture(self, target, vendor_dir, work, destination):
        self.assertEqual(target, self.target)
        if vendor_dir != self.vendor:
            raise ValueError("Missing pinned Liberica inputs")
        shutil.copytree(self.runtime, destination)
        for name in (self.source, self.sbom):
            shutil.copyfile(vendor_dir / name, work / name)
        return {
            "version": "27-fixture",
            "crtMinimum": "14.44.35211.0",
            "runtimeSha256": "a" * 64,
            "sourceName": self.source,
            "sourceSha256": self.hash(vendor_dir / self.source),
            "sbomName": self.sbom,
            "sbomSha256": self.hash(vendor_dir / self.sbom),
        }

    def build(self, output="assets", vendor_dir=None):
        folder = self.root / output
        result = windows.build(self.target, self.version, self.jar, self.jar_sha, vendor_dir or self.vendor, folder)
        return folder / result["archive"], folder / result["installer"]["name"], result

    def validate(self, archive, installer, archive_sha=None):
        work = Path(self.enterContext(tempfile.TemporaryDirectory(dir=self.root)))
        return portable_pair.verify_pair(
            self.target,
            self.version,
            archive,
            archive_sha or self.hash(archive),
            installer,
            self.jar,
            self.jar_sha,
            self.vendor,
            work,
        )

    def test_exact_package_and_helper_use_the_approved_inputs(self):
        archive, installer, result = self.build()
        self.assertEqual(self.validate(archive, installer), result)
        self.assertEqual(result["role"], "windows-package-rehearsal")
        self.assertEqual(self.vendor_snapshot.call_count, 2)
        self.assertEqual(self.transport.call_count, 2)
        self.assertEqual(self.builder.call_count, 4)
        root = f"gridgrind-{self.version}"
        with zipfile.ZipFile(archive) as package:
            names = package.namelist()
            directory = root + "/runtime/conf/"
            self.assertLess(names.index(directory), names.index(directory + "Zulu"))
            self.assertLess(names.index(directory + "Zulu"), names.index(directory + "alpha"))
            self.assertEqual(package.read(root + "/lib/gridgrind.jar"), self.jar.read_bytes())
            self.assertEqual(package.read(root + "/runtime/bin/java.exe"), b"java fixture")
            self.assertEqual(package.read(root + "/legal/LICENSE"), b"GridGrind fixture LICENSE")
            launcher_flags = json.loads(package.read(root + "/bin/gridgrind.exe"))[-1]
            self.assertEqual(package.read(root + "/bin/gridgrind.cmd"), windows.SCRIPT_LAUNCHER.read_bytes())
        link_flags = json.loads(installer.read_bytes())[-1]
        self.assertEqual(link_flags.count("-X "), 2)
        self.assertIn(f"-X {windows.CRT_LINK}=14.44.35211.0", link_flags)
        self.assertIn(f"-X {windows.CRT_LINK}=14.44.35211.0", launcher_flags)
        self.assertEqual(
            json.loads(link_flags.split("main.packagePins=", 1)[1][:-1]),
            {
                "target": self.target,
                "version": self.version,
                "bytes": archive.stat().st_size,
                "archiveSha256": self.hash(archive),
                "jarSha256": self.jar_sha,
            },
        )

    def test_regular_members_use_reproducible_deflate_with_supported_headers(self):
        archive, _, _ = self.build()
        rebuilt, _, _ = self.build(output="rebuilt")
        self.assertEqual(self.hash(archive), self.hash(rebuilt))
        with zipfile.ZipFile(archive) as package:
            regular = [member for member in package.infolist() if not member.is_dir()]
            self.assertTrue(regular)
            for member in regular:
                with self.subTest(member=member.filename):
                    self.assertEqual(member.compress_type, zipfile.ZIP_DEFLATED)
                    self.assertEqual(member.extract_version, 20)
                    self.assertEqual(member.flag_bits, 0)
                    self.assertEqual(member.extra, b"")
            self.assertTrue(
                all(member.compress_type == zipfile.ZIP_STORED for member in package.infolist() if member.is_dir())
            )

    def test_source_and_sbom_are_retained_by_name_and_hash(self):
        archive, _, facts = self.build()
        retained = archive.parent / "corresponding-source"
        self.assertCountEqual([path.name for path in retained.iterdir()], [self.source, self.sbom])
        for kind, asset in (("source", self.source), ("sbom", self.sbom)):
            with self.subTest(asset=asset):
                self.assertEqual(facts["runtime"][kind + "Name"], asset)
                self.assertEqual(self.hash(retained / asset), facts["runtime"][kind + "Sha256"])
                self.assertEqual((retained / asset).read_bytes(), (self.vendor / asset).read_bytes())

    def test_runtime_cannot_carry_app_local_microsoft_dlls(self):
        for name in ("vcruntime140.dll", "MSVCP140.DLL", "ucrtbase.dll", "api-ms-win-crt-runtime-l1-1-0.dll"):
            with self.subTest(name=name):
                dll = self.runtime / "bin/server" / name
                dll.write_bytes(b"fixture Microsoft runtime DLL")
                try:
                    with self.assertRaisesRegex(ValueError, "must come from the Windows system directory"):
                        self.build()
                    self.assertFalse((self.root / "assets").exists())
                    self.transport.assert_not_called()
                finally:
                    dll.unlink()

    def test_independent_verification_refuses_injected_microsoft_dll(self):
        archive, installer, _ = self.build()
        with zipfile.ZipFile(archive, "a") as package:
            package.writestr(f"gridgrind-{self.version}/runtime/bin/vcruntime140.dll", b"injected runtime")
        with self.assertRaisesRegex(ValueError, r"Microsoft runtime DLL.*vcruntime140.dll"):
            self.validate(archive, installer)
        self.assertEqual(self.vendor_snapshot.call_count, 1)
        self.assertEqual(self.transport.call_count, 1)

    def test_different_runtime_image_cannot_be_substituted_and_resealed(self):
        (self.runtime / "conf/alpha").write_bytes(b"different runtime bytes")
        alternate, helper, _ = self.build("other")
        (self.runtime / "conf/alpha").write_bytes(b"lowercase directory-order witness")
        with self.assertRaisesRegex(ValueError, "differs from the package rebuilt"):
            self.validate(alternate, helper)

    def test_different_installer_refuses_otherwise_valid_package(self):
        archive, installer, _ = self.build()
        installer.write_bytes(b"wrong installer for this otherwise valid package")
        with self.assertRaisesRegex(ValueError, "input length or SHA-256 differs"):
            self.validate(archive, installer)

    def test_build_refuses_unavailable_pinned_inputs(self):
        with self.assertRaisesRegex(ValueError, "Missing pinned Liberica inputs"):
            self.build(vendor_dir=self.root / "wrong")
        self.assertFalse((self.root / "assets").exists())
        self.transport.assert_not_called()

    def test_archive_role_needs_canonical_names_and_sha(self):
        archive, installer, _ = self.build()
        with self.assertRaisesRegex(ValueError, "input length or SHA-256 differs"):
            self.validate(archive, installer, archive_sha="f" * 64)
        renamed = installer.with_name("wrong.exe")
        installer.rename(renamed)
        with self.assertRaisesRegex(ValueError, "Unexpected portable asset names"):
            self.validate(archive, renamed)
