"""Independent fixtures for the Windows rehearsal package trust boundary."""

import hashlib
import io
import json
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from release_tooling import portable_pair
from release_tooling import portable_windows as windows
from release_tooling.qualify_windows_workbooks import main as qualify_workbooks


class WindowsPackageTest(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.commit = "e" * 40
        self.version = "1.2.3"
        self.target = "windows-arm64"
        self.jar = self.root / "gridgrind.jar"
        with zipfile.ZipFile(self.jar, "w") as archive:
            archive.writestr("META-INF/MANIFEST.MF", f"Implementation-Version: {self.version}\n")
            for name in ("LICENSE", "NOTICE", "PROJECT-NOTICE.md"):
                archive.writestr("licenses/" + name, f"GridGrind fixture {name}")
        self.jar_sha = self.hash(self.jar)
        self.runtime = self.root / "runtime"
        self.source_patch = windows.SOURCE_PATCH.read_bytes()
        self.source_patch_sha = hashlib.sha256(self.source_patch).hexdigest()
        files = {
            "release": f'SOURCE=".:git:{self.commit}+"\nOS_NAME="Windows"\nOS_ARCH="aarch64"\nJAVA_RUNTIME_VERSION="27-fixture"\n',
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
        (self.runtime / "openjdk-source.patch").write_bytes(self.source_patch)
        self.runtime_input = self.input()
        self.enterContext(patch.object(windows, "go_tool", return_value=(["go"], {})))
        self.builder = self.enterContext(patch.object(windows, "win_build", side_effect=self.fake_build))
        self.transport = self.enterContext(patch.object(windows, "verify_transport"))

    @staticmethod
    def hash(path):
        return hashlib.sha256(path.read_bytes()).hexdigest()

    def input(self, source=None):
        rows = {
            path.relative_to(self.runtime).as_posix(): (path.stat().st_size, self.hash(path))
            if path.is_file()
            else None
            for path in self.runtime.rglob("*")
        }
        rows["."] = None
        contents = json.dumps(rows, sort_keys=True, separators=(",", ":")).encode()
        return windows.RuntimeInput(
            self.runtime,
            source or self.commit,
            self.source_patch_sha,
            hashlib.sha256(contents).hexdigest(),
            "14.44.35230",
        )

    @staticmethod
    def fake_build(_tool, target, output, source, *flags):
        output.write_bytes(json.dumps([target, source, *flags]).encode())

    def build(self, output="assets", runtime=None):
        folder = self.root / output
        result = windows.build(self.target, self.version, self.jar, self.jar_sha, runtime or self.runtime_input, folder)
        return folder / result["archive"], folder / result["installer"]["name"], result

    def validate(self, archive, installer, archive_sha=None, trust_runtime=True):
        work = Path(self.enterContext(tempfile.TemporaryDirectory(dir=self.root)))
        return portable_pair.verify_pair(
            self.target,
            self.version,
            archive,
            archive_sha or self.hash(archive),
            installer,
            self.jar,
            self.jar_sha,
            self.root,
            work,
            windows_runtime=self.runtime_input if trust_runtime else None,
        )

    def test_exact_package_and_helper_use_the_approved_inputs(self):
        archive, installer, result = self.build()
        self.assertEqual(self.validate(archive, installer), result)
        self.assertEqual(result["role"], "windows-package-rehearsal")
        self.assertEqual(result["runtime"]["sourceCommit"], self.commit)
        self.assertEqual(result["runtime"]["sourcePatchSha256"], self.source_patch_sha)
        self.assertEqual(self.transport.call_count, 2)
        self.assertEqual(self.builder.call_count, 4)
        root = f"gridgrind-{self.version}"
        with zipfile.ZipFile(archive) as package:
            names = package.namelist()
            directory = root + "/runtime/conf/"
            self.assertLess(names.index(directory), names.index(directory + "Zulu"))
            self.assertLess(names.index(directory + "Zulu"), names.index(directory + "alpha"))
            self.assertEqual(package.read(root + "/lib/gridgrind.jar"), self.jar.read_bytes())
            self.assertEqual(package.read(root + "/runtime/openjdk-source.patch"), self.source_patch)
            self.assertEqual(package.read(root + "/legal/LICENSE"), b"GridGrind fixture LICENSE")
            launcher_flags = json.loads(package.read(root + "/bin/gridgrind.exe"))[-1]
        link_flags = json.loads(installer.read_bytes())[-1]
        self.assertIn("-X main.qualifyMarkedArchives=yes", link_flags)
        self.assertIn(f"-X {windows.CRT_LINK}=14.44.35230", link_flags)
        self.assertIn(f"-X {windows.CRT_LINK}=14.44.35230", launcher_flags)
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

    def test_trusted_runtime_cannot_carry_app_local_microsoft_dlls(self):
        for name in ("MSVCP140.DLL", "ucrtbase.dll", "api-ms-win-crt-runtime-l1-1-0.dll"):
            with self.subTest(name=name):
                dll = self.runtime / "bin/server" / name
                dll.write_bytes(b"fixture Microsoft runtime DLL")
                try:
                    with self.assertRaisesRegex(ValueError, "must come from the Windows system directory"):
                        self.build(runtime=self.input())
                    self.assertFalse((self.root / "assets").exists())
                finally:
                    dll.unlink()

    def test_runtime_tampering_refuses_even_if_a_different_package_is_resealed(self):
        (self.runtime / "conf/alpha").write_bytes(b"different runtime bytes")
        with self.assertRaisesRegex(ValueError, "runtime inventory differs"):
            self.build()
        self.assertFalse((self.root / "assets").exists())
        alternate, helper, _ = self.build("other", self.input())
        # Restore the independent authority while retaining the different ZIP and helper.
        (self.runtime / "conf/alpha").write_bytes(b"lowercase directory-order witness")
        with self.assertRaisesRegex(ValueError, "differs from the package rebuilt"):
            self.validate(alternate, helper)

    def test_runtime_source_and_installer_must_match_exactly(self):
        with self.assertRaisesRegex(ValueError, "does not identify the trusted source build"):
            self.build(runtime=self.input("f" * 40))
        archive, installer, _ = self.build()
        installer.write_bytes(b"wrong installer for this otherwise valid package")
        with self.assertRaisesRegex(ValueError, "input length or SHA-256 differs"):
            self.validate(archive, installer)

    def test_exact_runtime_inventory_cannot_substitute_architecture_or_omit_notices(self):
        release = self.runtime / "release"
        original = release.read_bytes()
        release.write_bytes(original.replace(b'OS_ARCH="aarch64"', b'OS_ARCH="x86_64"'))
        with self.assertRaisesRegex(ValueError, "architecture"):
            self.build(runtime=self.input())
        release.write_bytes(original)
        (self.runtime / "legal/java.base/ASSEMBLY_EXCEPTION").unlink()
        with self.assertRaisesRegex(ValueError, "Missing or oversized Windows runtime notice"):
            self.build(runtime=self.input())

    def test_exact_inventory_cannot_substitute_the_backport_or_claim_pristine_source(self):
        source_patch = self.runtime / "openjdk-source.patch"
        with self.subTest("missing corresponding source"):
            source_patch.unlink()
            with self.assertRaisesRegex(ValueError, "missing the exact corresponding-source backport"):
                self.build(runtime=self.input())
        with self.subTest("changed corresponding source"):
            source_patch.write_bytes(self.source_patch + b"changed")
            with self.assertRaisesRegex(ValueError, "missing the exact corresponding-source backport"):
                self.build(runtime=self.input())
        source_patch.write_bytes(self.source_patch)
        release = self.runtime / "release"
        release.write_bytes(release.read_bytes().replace(b'+"', b'"'))
        with self.assertRaisesRegex(ValueError, "does not identify the trusted source build"):
            self.build(runtime=self.input())

    def test_build_rejects_recursive_runtime_copy(self):
        output = self.runtime / "output"
        with self.assertRaisesRegex(ValueError, "outside the runtime input"):
            windows.build(self.target, self.version, self.jar, self.jar_sha, self.runtime_input, output)
        self.assertEqual(self.input(), self.runtime_input)

    def test_archive_role_needs_canonical_names_sha_and_explicit_rehearsal_authority(self):
        archive, installer, _ = self.build()
        with self.assertRaisesRegex(ValueError, "Windows package verification is gated"):
            self.validate(archive, installer, trust_runtime=False)
        with self.assertRaisesRegex(ValueError, "input length or SHA-256 differs"):
            self.validate(archive, installer, archive_sha="f" * 64)
        renamed = installer.with_name("wrong.exe")
        installer.rename(renamed)
        with self.assertRaisesRegex(ValueError, "Unexpected portable asset names"):
            self.validate(archive, renamed)

    def workbook_entrypoint(self):
        (self.root / "SHA256SUMS").write_text(f"{self.jar_sha}  gridgrind.jar\n")
        return qualify_workbooks

    def test_source_built_workbook_suite_receives_verified_direct_tree_and_exact_assets(self):
        main = self.workbook_entrypoint()
        source = self.root / "source"
        source.mkdir()
        identity = ".:git:" + self.commit + "+\n"
        (self.root / "expected-source").write_text(identity)
        (self.root / "msvc-minimum").write_text("14.44.35230\n")
        (source / ".src-rev").write_text(identity)
        for notice in ("LICENSE", "ADDITIONAL_LICENSE_INFO", "ASSEMBLY_EXCEPTION"):
            (source / notice).write_bytes((self.runtime / "legal/java.base" / notice).read_bytes())
        expected_command = ["go", "test", "-count=1", "-v", "-run", "^TestSealedWorkbook$", "."]

        def verify_suite(command, *, check, timeout, cwd, env):
            self.assertEqual(command, expected_command)
            self.assertEqual(cwd, windows.MODULE)
            self.assertTrue(check)
            self.assertEqual(timeout, 120)
            direct = Path(env["GRIDGRIND_QUALIFIED_PACKAGE"])
            archive = Path(env["GRIDGRIND_QUALIFIED_ARCHIVE"])
            installer = Path(env["GRIDGRIND_QUALIFIED_INSTALLER"])
            self.assertEqual(env["GRIDGRIND_QUALIFIED_MARKED"], "yes")
            self.assertEqual(direct.parent.name, "independently-verified")
            self.assertEqual(archive.parent.name, "produced")
            self.assertEqual(installer.parent, archive.parent)
            self.assertEqual(installer.name, "install-gridgrind-windows-arm64.exe")
            with zipfile.ZipFile(archive) as package:
                self.assertEqual(
                    package.read(f"{direct.name}/runtime/bin/java.exe"), (direct / "runtime/bin/java.exe").read_bytes()
                )
                self.assertEqual(package.read(f"{direct.name}/lib/gridgrind.jar"), self.jar.read_bytes())
            self.assertEqual(self.transport.call_count, 2)
            self.assertEqual(self.builder.call_count, 4)

        kit = self.root / "desktop-kit"
        args = [
            "qualify_windows_workbooks",
            str(self.root),
            "--openjdk-build",
            str(self.root),
            "--desktop-kit",
            str(kit),
        ]
        with (
            patch.object(sys, "argv", args),
            patch("subprocess.check_output", return_value="arm64"),
            patch.dict(main.__globals__, {"packager_commit": lambda: self.commit}),
            patch("subprocess.run", side_effect=verify_suite) as suite,
            redirect_stdout(io.StringIO()),
        ):
            main()
        suite.assert_called_once()
        manifest = json.loads((kit / "desktop-kit.json").read_bytes())
        self.assertEqual(manifest["packagerCommit"], self.commit)
        self.assertEqual(manifest["desktopChecks"], "pending")
        self.assertEqual(manifest["nativeWorkbookChecks"], "passed")
        self.assertEqual(manifest["package"]["jarSha256"], self.jar_sha)
        archive, installer = manifest["package"]["archive"], manifest["package"]["installer"]["name"]
        self.assertCountEqual(
            [row.name for row in kit.iterdir()], [archive, installer, "desktop-kit.json", "SHA256SUMS"]
        )
        self.assertEqual(
            dict(reversed(line.split("  ")) for line in (kit / "SHA256SUMS").read_text().splitlines()),
            {name: self.hash(kit / name) for name in (archive, installer)},
        )

    def test_desktop_kit_refuses_changed_bytes_and_never_replaces_existing_directory(self):
        main = self.workbook_entrypoint()
        retain = main.__globals__["retain_desktop_kit"]
        archive, installer, facts = self.build()
        kit = self.root / "kit"
        installer.write_bytes(b"changed after the test")
        with self.assertRaisesRegex(ValueError, "length or SHA-256 differs"):
            retain(kit, archive, installer, facts, self.commit)
        self.assertFalse(kit.exists())
        kit.mkdir()
        (kit / "owner").write_bytes(b"keep")
        with self.assertRaises(FileExistsError):
            retain(kit, archive, installer, facts, self.commit)
        self.assertEqual((kit / "owner").read_bytes(), b"keep")

    def test_workbook_rehearsal_preserves_the_liberica_route(self):
        main = self.workbook_entrypoint()

        def vendor_download(url, output, size, expected):
            self.assertIn("bellsoft-jre27.0.1.1%2B5-windows-aarch64.zip", url)
            self.assertEqual(
                (size, expected), (43812876, "6e575cd9191fb3b4257d10307a22f63b2aa54911fecb1d09ef5cba1270ba69ee")
            )
            with zipfile.ZipFile(output, "w") as archive:
                archive.writestr("jre-27.0.1.1/bin/java.exe", b"Liberica fixture")

        def legacy_command(command, **options):
            if command[:2] == ["go", "build"]:
                self.assertIn("-trimpath", command)
                Path(command[command.index("-o") + 1]).write_bytes(b"Go fixture")
                return
            self.assertEqual(command, ["go", "test", "-count=1", "-v", "-run", "^TestSealedWorkbook$", "."])
            env = options["env"]
            package = Path(env["GRIDGRIND_QUALIFIED_PACKAGE"])
            self.assertEqual((package / "runtime/bin/java.exe").read_bytes(), b"Liberica fixture")
            self.assertEqual((package / "lib/gridgrind.jar").read_bytes(), self.jar.read_bytes())
            self.assertEqual(Path(env["GRIDGRIND_QUALIFIED_INSTALLER"]).name, "installer.exe")

        args = ["qualify_windows_workbooks", str(self.root)]
        with (
            patch.object(sys, "argv", args),
            patch("subprocess.check_output", return_value="arm64"),
            patch.dict(main.__globals__, {"download": vendor_download}),
            patch("subprocess.run", side_effect=legacy_command) as commands,
        ):
            main()
        self.assertEqual(commands.call_count, 3)
        self.builder.assert_not_called()
        self.transport.assert_not_called()


if __name__ == "__main__":
    unittest.main()
