"""Portable tar cases that distinguish approved vendor aliases from unsafe nodes."""

import gzip
import io
from pathlib import Path
import sys
import tarfile
import tempfile
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import portable_archive as archives


class VendorArchiveTest(unittest.TestCase):
    def make_archive(self, path, aliases, contents=b'vendor notice'):
        with tarfile.open(path, 'w:gz', format=tarfile.USTAR_FORMAT) as made:
            for name in ('jre', 'jre/legal', 'jre/legal/origin', 'jre/legal/alias', 'jre/lib'):
                node = tarfile.TarInfo(name)
                node.type = tarfile.DIRTYPE
                node.mode = 0o755
                made.addfile(node)
            node = tarfile.TarInfo('jre/legal/origin/LICENSE')
            node.mode = 0o444
            node.size = len(contents)
            made.addfile(node, io.BytesIO(contents))
            for name, target in aliases:
                node = tarfile.TarInfo(name)
                node.type = tarfile.SYMTYPE
                node.linkname = target
                node.mode = 0o777
                made.addfile(node)

    def test_materializes_only_the_validated_legal_target(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp)
            tar = path / 'input.tar.gz'
            self.make_archive(tar, [('jre/legal/alias/LICENSE', '../origin/LICENSE')])
            image = archives.extract(tar, path, 'jre', legal_aliases=True)
            original = image / 'legal/origin/LICENSE'
            alias = image / 'legal/alias/LICENSE'
            self.assertEqual(alias.read_bytes(), b'vendor notice')
            self.assertEqual(original.read_bytes(), alias.read_bytes())
            self.assertEqual(alias.stat().st_mode & 0o777, 0o444)
            self.assertFalse(alias.is_symlink())
            self.assertNotEqual(original.stat().st_ino, alias.stat().st_ino)
            with self.assertRaisesRegex(ValueError, 'special node'):
                with gzip.open(tar, 'rb') as raw:
                    archives.archive_members(raw, 'jre')

    def test_refuses_escaping_nonlegal_and_multihop_aliases_before_extracting(self):
        for aliases in (
            [('jre/lib/LICENSE', '../legal/origin/LICENSE')],
            [('jre/legal/alias/LICENSE', '../../lib/LICENSE')],
            [('jre/legal/alias/LICENSE', '/other/LICENSE')],
            [('jre/legal/alias/LICENSE', '../origin/nonexistent')],
            [('jre/legal/alias/LICENSE', '../origin/ALIAS'), ('jre/legal/origin/ALIAS', '../origin/LICENSE')],
        ):
            with self.subTest(aliases=aliases), tempfile.TemporaryDirectory() as temp:
                path = Path(temp)
                archive = path / 'input.tar.gz'
                self.make_archive(archive, aliases)
                with self.assertRaises(ValueError):
                    archives.extract(archive, path, 'jre', legal_aliases=True)
                self.assertEqual(list(path.iterdir()), [archive])

    def test_two_terminal_blocks_can_span_tar_records(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp)
            archive = path / 'input.tar.gz'
            contents = b'x' * (13 * 512)
            self.make_archive(archive, [], contents)
            image = archives.extract(archive, path, 'jre')
            self.assertEqual((image / 'legal/origin/LICENSE').read_bytes(), contents)
