"""Protect exact release selection and separate runner routing from native evidence."""

import unittest

from release_tooling import portable_targets as targets


class PublicationTargetsTest(unittest.TestCase):
    def test_only_the_three_approved_targets_can_publish(self):
        expected = ("macos-arm64", "linux-x64", "linux-arm64")
        self.assertEqual(targets.publishable_targets(), expected)
        self.assertEqual(targets.validate_publication_targets(reversed(expected)), expected)
        self.assertTrue(targets.TARGETS["windows-x64"].gated)
        self.assertTrue(targets.TARGETS["windows-arm64"].gated)

    def test_publication_refuses_unknown_gated_missing_and_duplicate_targets(self):
        approved = ("macos-arm64", "linux-x64", "linux-arm64")
        for supplied in (
            (*approved, "windows-x64"),
            (*approved, "unknown-arm64"),
            approved[:-1],
            (*approved, approved[-1]),
        ):
            with self.subTest(supplied=supplied), self.assertRaises(ValueError):
                targets.validate_publication_targets(supplied)

    def test_windows_runners_are_distinct_from_desktop_evidence(self):
        rows = targets.target_matrix("windows")["include"]
        self.assertEqual(
            [(row["target"], row["runner"], row["arch"]) for row in rows],
            [("windows-x64", "windows-2025", "amd64"), ("windows-arm64", "windows-11-arm", "arm64")],
        )
        self.assertEqual(targets.target_matrix("windows", targets.publishable_targets()), {"include": []})
        for row in rows:
            native = targets.TARGETS[row["target"]]
            self.assertEqual((native.system, native.release, native.filesystem), ("Windows 11", "25H2", "ntfs"))

    def test_linux_release_matrix_keeps_native_runner_labels(self):
        rows = targets.target_matrix("linux", targets.publishable_targets())["include"]
        self.assertEqual(
            [(row["target"], row["runner"], row["arch"]) for row in rows],
            [("linux-x64", "ubuntu-26.04", "amd64"), ("linux-arm64", "ubuntu-26.04-arm", "arm64")],
        )

    def test_bootstrap_assets_follow_only_the_selected_families(self):
        self.assertEqual(targets.bootstrap_asset_names(targets.publishable_targets()), ("install.sh",))
        self.assertEqual(targets.bootstrap_asset_names(("windows-x64",)), ("install.ps1",))
        self.assertEqual(targets.bootstrap_asset_names(("windows-x64", "linux-arm64")), ("install.sh", "install.ps1"))
        with self.assertRaises(ValueError):
            targets.bootstrap_asset_names(("unknown-arm64",))
