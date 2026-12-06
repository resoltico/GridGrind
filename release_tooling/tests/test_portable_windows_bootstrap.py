import hashlib
import io
import tempfile
import unittest
import zipfile
from pathlib import Path

from release_tooling import portable_windows_bootstrap as bootstrap
from release_tooling.portable_targets import asset_names


def pe_image(machine):
    image = bytearray(90)
    image[:2] = b"MZ"
    image[60:64] = (64).to_bytes(4, "little")
    image[64:68] = b"PE\x00\x00"
    image[68:70] = machine.to_bytes(2, "little")
    image[88:90] = b"\x0b\x02"
    return image


class PortableWindowsBootstrapTest(unittest.TestCase):
    version = "1.2.3+proof"

    def setUp(self):
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.assets = Path(scratch.name)
        package = io.BytesIO()
        with zipfile.ZipFile(package, "w") as archive:
            archive.writestr("inventory-fixture", b"candidate")
        for target, machine in {"windows-x64": 0x8664, "windows-arm64": 0xAA64}.items():
            archive, helper = asset_names(self.version, target)
            (self.assets / archive).write_bytes(package.getvalue())
            (self.assets / helper).write_bytes(pe_image(machine))

    def inventory(self, extra=""):
        records = [
            f"{hashlib.sha256(asset.read_bytes()).hexdigest()}  {asset.name}\n"
            for asset in sorted(self.assets.iterdir())
            if asset.name != "SHA256SUMS"
        ]
        contents = ("".join(records) + extra).encode("ascii")
        (self.assets / "SHA256SUMS").write_bytes(contents)
        return hashlib.sha256(contents).hexdigest()

    def test_pins_both_architectures_and_a_fixed_tag(self):
        script = bootstrap.render(self.version, self.assets, self.inventory())
        self.assertIn("exit $installerExit", script)
        self.assertNotIn("latest", script)
        for target in ("windows-x64", "windows-arm64"):
            self.assertIn(f"'{target}' = @{{", script)
            for name in asset_names(self.version, target):
                path = self.assets / name
                self.assertIn(f"Name = '{name}'", script)
                self.assertIn("releases/download/v1.2.3%2Bproof/" + name.replace("+", "%2B"), script)
                self.assertIn(
                    f"Bytes = {path.stat().st_size}; Sha256 = '{hashlib.sha256(path.read_bytes()).hexdigest()}'", script
                )

    def test_rehearsal_uses_private_origin_with_the_same_exact_asset_pins(self):
        trusted = self.inventory()
        default = bootstrap.render(self.version, self.assets, trusted, paste=True)
        private = bootstrap.render(
            self.version, self.assets, trusted, paste=True, rehearsal_url="https://win-qa.example.test:8443/candidate/"
        )
        self.assertEqual(
            private,
            default.replace(
                "https://github.com/resoltico/GridGrind/releases/download/v1.2.3%2Bproof/",
                "https://win-qa.example.test:8443/candidate/",
            ),
        )

    def test_rehearsal_refuses_unsafe_or_ambiguous_origins(self):
        trusted = self.inventory()
        for url in (
            "http://qa.example.test",
            "https://user@qa.example.test",
            "https://qa.example.test?token=x",
            "https://qa.example.test/#fragment",
            "https://qa.example.test/a/../b",
            "https://qa.example.test/o'neil",
            "https://qa.example.test/%2e%2e",
            "https://qa.example.test:0",
        ):
            with self.subTest(url=url), self.assertRaisesRegex(ValueError, "HTTPS rehearsal"):
                bootstrap.render(self.version, self.assets, trusted, rehearsal_url=url)

    def test_paste_keeps_the_host_open_and_preserves_installer_status(self):
        script = bootstrap.render(self.version, self.assets, self.inventory(), paste=True, uninstall=True)
        self.assertTrue(script.startswith("& {\nfunction Initialize-GridGrindWindows"))
        self.assertTrue(script.endswith("} uninstall\n"))
        self.assertIn("$global:LASTEXITCODE = $installerExit", script)
        self.assertNotIn("\nexit $installerExit", script)
        self.assertNotIn("ExecutionPolicy", script)

    def test_refuses_inventory_with_wrong_trusted_digest(self):
        self.inventory()
        with self.assertRaisesRegex(ValueError, "SHA-256 differs"):
            bootstrap.render(self.version, self.assets, "0" * 64)

    def test_refuses_asset_changed_after_inventory(self):
        trusted = self.inventory()
        _, helper = asset_names(self.version, "windows-arm64")
        (self.assets / helper).write_bytes(pe_image(0xAA64) + b"new bytes")
        with self.assertRaisesRegex(ValueError, "SHA-256 differs"):
            bootstrap.render(self.version, self.assets, trusted)

    def test_refuses_resealed_wrong_architecture_even_with_valid_pins(self):
        _, helper = asset_names(self.version, "windows-arm64")
        (self.assets / helper).write_bytes(pe_image(0x8664))
        with self.assertRaisesRegex(ValueError, "Wrong installer PE architecture"):
            bootstrap.render(self.version, self.assets, self.inventory())

    def test_refuses_duplicate_checksum_records(self):
        _, helper = asset_names(self.version, "windows-x64")
        trusted = self.inventory(f"{'0' * 64}  {helper}\n")
        with self.assertRaisesRegex(ValueError, "Duplicate release checksum"):
            bootstrap.render(self.version, self.assets, trusted)

    def test_supplied_release_subset_only_renders_verified_targets(self):
        absent_archive, absent_helper = asset_names(self.version, "windows-arm64")
        for missing in (absent_archive, absent_helper):
            (self.assets / missing).unlink()
        script = bootstrap.render(self.version, self.assets, self.inventory(), targets=("windows-x64",))
        self.assertIn("'windows-x64' = @{", script)
        self.assertNotIn("'windows-arm64' = @{", script)
        self.assertIn("has no Windows package for", script)

    def test_needs_both_architectures(self):
        _, helper = asset_names(self.version, "windows-x64")
        (self.assets / helper).unlink()
        with self.assertRaisesRegex(ValueError, "Missing release assets for windows-x64"):
            bootstrap.render(self.version, self.assets, self.inventory())


if __name__ == "__main__":
    unittest.main()
