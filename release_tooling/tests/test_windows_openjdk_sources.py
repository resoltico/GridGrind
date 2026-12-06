"""Verify the exact source and recipe binding of the Windows OpenJDK bundle."""

import hashlib
import io
import json
import tarfile
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from release_tooling import windows_openjdk_sources as sources


class WindowsOpenJdkSourceTest(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.revision = "a" * 40
        self.base = "b" * 40
        self.overlay = "c" * 40
        self.patch = f"From {self.overlay} fixture\n".encode()
        self.archive = self.root / "upstream.tar.gz"
        self.output = self.root / "bundle.tar"
        self.notices = {
            name: f"upstream {name}\n".encode() for name in ("LICENSE", "ADDITIONAL_LICENSE_INFO", "ASSEMBLY_EXCEPTION")
        }
        self.fixture_archive(self.notices)
        self.git_objects = {
            "scripts/rehearse-windows-openjdk.sh": self.recipe(),
            "release/portable-windows/openjdk-source.patch": self.patch,
            ".github/workflows/windows-openjdk-rehearsal.yml": b"workflow fixture",
        }
        self.enterContext(patch.object(sources, "git", side_effect=self.git))

    def fixture_archive(self, notices):
        with tarfile.open(self.archive, "w:gz") as archive:
            for name, data in notices.items():
                member = tarfile.TarInfo(f"jdk27u-{self.base}/{name}")
                member.size = len(data)
                archive.addfile(member, io.BytesIO(data))

    def recipe(self):
        return (
            f"source_commit={self.base}\n"
            f"source_sha256={hashlib.sha256(self.archive.read_bytes()).hexdigest()}\n"
            f"patch_sha256={hashlib.sha256(self.patch).hexdigest()}\n"
        ).encode()

    def git(self, operation, argument):
        self.assertEqual(operation, "show")
        revision, path = argument.split(":", 1)
        self.assertEqual(revision, self.revision)
        return self.git_objects[path]

    def test_exact_bundle_contents_are_reproducible(self):
        second = self.root / "second.tar"
        digest = sources.bundle(self.revision, self.archive, self.output)
        self.assertEqual(digest, sources.bundle(self.revision, self.archive, second))
        with tarfile.open(self.output) as archive:
            entries = {member.name: archive.extractfile(member).read() for member in archive}
        self.assertEqual(entries["openjdk-source.tar.gz"], self.archive.read_bytes())
        self.assertEqual(entries["release/portable-windows/openjdk-source.patch"], self.patch)
        for name, data in self.notices.items():
            self.assertEqual(entries["openjdk-notices/" + name], data)
        self.assertEqual(
            json.loads(entries["provenance.json"]),
            {
                "gridgrindCommit": self.revision,
                "openjdkCommit": self.base,
                "openjdkPatchCommit": self.overlay,
                "openjdkArchiveSha256": "sha256:" + hashlib.sha256(self.archive.read_bytes()).hexdigest(),
                "openjdkPatchSha256": "sha256:" + hashlib.sha256(self.patch).hexdigest(),
                "runtimeSource": f".:git:{self.base}+",
            },
        )
        checksums = {name: hashlib.sha256(data).hexdigest() for name, data in entries.items() if name != "SHA256SUMS"}
        self.assertEqual(
            {name: sha for sha, name in (line.split("  ") for line in entries["SHA256SUMS"].decode().splitlines())},
            checksums,
        )
        with self.assertRaisesRegex(ValueError, "Choose a new"):
            sources.bundle(self.revision, self.archive, self.output)
        self.assertEqual(self.output.read_bytes(), second.read_bytes())

    def test_bundle_includes_runtime_staging_helper_when_called_by_the_workflow(self):
        self.git_objects[sources.WORKFLOW] = f"run: ./{sources.STAGE}".encode()
        self.git_objects[sources.STAGE] = b"stage script fixture"
        sources.bundle(self.revision, self.archive, self.output)
        with tarfile.open(self.output) as archive:
            self.assertEqual(archive.extractfile(sources.STAGE).read(), self.git_objects[sources.STAGE])
            self.assertIn(sources.STAGE.encode(), archive.extractfile("SHA256SUMS").read())

    def test_refuses_substituted_source_and_patch_or_missing_notice(self):
        self.archive.write_bytes(self.archive.read_bytes() + b"altered")
        with self.assertRaisesRegex(ValueError, "archive SHA-256"):
            sources.bundle(self.revision, self.archive, self.output)
        self.notices.pop("ASSEMBLY_EXCEPTION")
        self.fixture_archive(self.notices)
        self.git_objects["scripts/rehearse-windows-openjdk.sh"] = self.recipe()
        with self.assertRaisesRegex(ValueError, "notice is missing"):
            sources.bundle(self.revision, self.archive, self.output)
        self.git_objects["release/portable-windows/openjdk-source.patch"] += b"altered"
        with self.assertRaisesRegex(ValueError, "patch differs"):
            sources.bundle(self.revision, self.archive, self.output)
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
