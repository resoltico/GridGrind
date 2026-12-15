"""Independent macOS package-producer checks for archive names, types and modes."""

import gzip
import io
import os
import stat
import sys
import tarfile
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from release_tooling import portable_archive as archives


class ArchiveTest(unittest.TestCase):
    def archive(self, *nodes, format=tarfile.USTAR_FORMAT):
        data = io.BytesIO()
        with tarfile.open(fileobj=data, mode="w", format=format) as archive:
            for name, kind, mode in nodes:
                info = tarfile.TarInfo(name)
                info.type = kind
                info.mode = mode
                if kind in (tarfile.SYMTYPE, tarfile.LNKTYPE):
                    info.linkname = "image/ordinary"
                if kind == tarfile.REGTYPE:
                    info.size = 3
                archive.addfile(info, io.BytesIO(b"abc"))
        data.seek(0)
        return data

    def test_refuses_unsafe_or_normalization_alias_names_before_extracting(self):
        root = ("image", tarfile.DIRTYPE, 0o755)
        ordinary = ("image/ordinary", tarfile.REGTYPE, 0o644)
        for name in (
            "/image/escape",
            "image/../escape",
            "image/./escape",
            "image//escape",
            "image/ordinary",
            "image/ORDINARY",
            "other/escape",
            "image/missing/parent",
        ):
            with self.subTest(name=name), tempfile.TemporaryDirectory() as temp:
                directory = Path(temp)
                archive = directory / "image.tar.gz"
                archive.write_bytes(gzip.compress(self.archive(root, ordinary, (name, tarfile.REGTYPE, 0o644)).read()))
                with self.assertRaises(ValueError):
                    archives.extract(archive, directory, "image")
                self.assertEqual(list(directory.iterdir()), [archive])
        for name in ("image/café", "image/cafe\N{COMBINING ACUTE ACCENT}"):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, "extension"):
                archives.archive_members(
                    self.archive(root, (name, tarfile.REGTYPE, 0o644), format=tarfile.PAX_FORMAT), "image"
                )

    def test_refuses_links_sparse_extensions_devices_modes_and_totals(self):
        root = ("image", tarfile.DIRTYPE, 0o755)
        for kind, mode in (
            (tarfile.SYMTYPE, 0o644),
            (tarfile.LNKTYPE, 0o644),
            (tarfile.FIFOTYPE, 0o644),
            (tarfile.CHRTYPE, 0o644),
            (tarfile.GNUTYPE_SPARSE, 0o644),
            (tarfile.REGTYPE, 0o4755),
            (tarfile.DIRTYPE, 0o1755),
            (tarfile.DIRTYPE, 0o2755),
        ):
            with self.subTest(kind=kind, mode=mode), self.assertRaises(ValueError):
                archives.archive_members(self.archive(root, ("image/file", kind, mode)), "image")
        with patch.object(archives, "MAX_BYTES", 2), self.assertRaisesRegex(ValueError, "inventory limits"):
            archives.archive_members(self.archive(root, ("image/file", tarfile.REGTYPE, 0o644)), "image")
        with patch.object(archives, "MAX_MEMBERS", 1), self.assertRaisesRegex(ValueError, "inventory limits"):
            archives.archive_members(self.archive(root, ("image/file", tarfile.REGTYPE, 0o644)), "image")

    @unittest.skipIf(sys.platform == "win32", "archive fixture requires POSIX file modes")
    def test_vendor_directory_mode_is_normalized_and_output_mode_is_preserved(self):
        root = ("image", tarfile.DIRTYPE, 0o2755)
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            archive = directory / "vendor.tar.gz"
            archive.write_bytes(gzip.compress(self.archive(root, ("image/file", tarfile.REGTYPE, 0o444)).read()))
            with self.assertRaisesRegex(ValueError, "mode"):
                archives.extract(archive, directory, "image")
            previous = os.umask(0o077)
            try:
                image = archives.extract(archive, directory, "image", vendor=True)
            finally:
                os.umask(previous)
            self.assertEqual(stat.S_IMODE(image.stat().st_mode), 0o755)
            self.assertEqual(stat.S_IMODE((image / "file").stat().st_mode), 0o444)
