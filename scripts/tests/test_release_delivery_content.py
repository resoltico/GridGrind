"""Exercise the actual candidate content verifier with discriminating class headers."""
import contextlib
import hashlib
import json
from pathlib import Path
import struct
import sys
import tarfile
import tempfile
import unittest
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import release_delivery as delivery

ROOT = Path(__file__).resolve().parents[2]
VERSION = '0.0.0-content-control'
PREFIX = delivery.PREFIX
PROJECT = 'dev/erst/gridgrind/Example.class'
REPAIR = 'org/apache/poi/Example.class'


def header(major=71, minor=0):
    return struct.pack('>IHHH', 0xCAFEBABE, minor, major, 1)


def sha(data):
    return hashlib.sha256(data).hexdigest()


class DeliveryContentTest(unittest.TestCase):
    def verify(self, project, repair):
        with tempfile.TemporaryDirectory() as temp, contextlib.chdir(temp):
            Path('gradle.properties').write_bytes((ROOT / 'gradle.properties').read_bytes())
            Path('NOTICE').write_bytes(b'local notice')
            source = b'synthetic source'
            recipe = b'{}'
            manifest = {
                'component': {'group': 'dev.erst.gridgrind', 'artifact': 'native-provider', 'version': VERSION},
                'recipeManifestSha256': sha(recipe),
                'classes': {REPAIR: sha(repair or b'')},
                'sources': [{'component': 'helper', 'sourcePath': 'Example.java', 'sha256': sha(source)}],
            }
            stock = b'synthetic publisher class bytes'
            with zipfile.ZipFile('stock.jar', 'w') as archive:
                archive.writestr(REPAIR, stock)
            file = Path('gridgrind.jar')
            with zipfile.ZipFile(file, 'w') as archive:
                entries = {
                    'META-INF/NOTICE': Path('NOTICE').read_bytes(),
                    'META-INF/maven/dev.erst.gridgrind/native-provider/pom.properties':
                        f'version={VERSION}\nartifactId=native-provider\n',
                    PREFIX + 'manifest.json': json.dumps(manifest),
                    PREFIX + 'repairs.json': recipe,
                    PREFIX + 'required-classes.list': 'org.apache.poi.Example\n',
                    PREFIX + 'sources/modified/helper/Example.java': source,
                    REPAIR: stock,
                }
                for name in ('LICENSE-APACHE-2.0', 'LICENSE-AGPL-3.0-only', 'NOTICE'):
                    entries[PREFIX + name] = b'synthetic capsule legal text'
                if project is not None:
                    entries[PROJECT] = project
                if repair is not None:
                    entries[PREFIX + 'classes/' + REPAIR] = repair
                for name, value in entries.items():
                    archive.writestr(name, value)
            distribution = 'gridgrind-' + VERSION
            members = [(file, distribution + '/lib/gridgrind.jar'), (Path('NOTICE'), distribution + '/NOTICE')]
            with zipfile.ZipFile(distribution + '.zip', 'w') as archive:
                for path, name in members:
                    archive.write(path, name)
            with tarfile.open(distribution + '.tar', 'w') as archive:
                for path, name in members:
                    archive.add(path, name)
            components = [{'group': 'org.apache.poi', 'sha256': sha(Path('stock.jar').read_bytes()), 'file': 'stock.jar'}]
            return delivery.inspect_content(file, components, VERSION, Path.cwd(), ['NOTICE'])

    def test_java_27_delivery_headers_pass(self):
        result = self.verify(header(), header())
        self.assertEqual(71, result['classFileMajor'])
        self.assertEqual(1, result['projectClasses'])
        self.assertEqual(1, result['repairClasses'])

    def test_both_class_owners_reject_wrong_or_malformed_headers(self):
        for bad, message in (
            (header(70), 'Class bytecode target differs'),
            (header(72), 'Class bytecode target differs'),
            (header()[:8], 'Invalid class header'),
            (b'junk' + header()[4:], 'Invalid class header'),
            (header(minor=65535), 'including preview'),
        ):
            for project, repair in ((bad, header()), (header(), bad)):
                with self.subTest(bad=bad, project=project), self.assertRaisesRegex(delivery.CandidateError, message):
                    self.verify(project, repair)

    def test_both_class_owners_require_class_entries(self):
        with self.assertRaisesRegex(delivery.CandidateError, 'Missing project classes'):
            self.verify(None, header())
        with self.assertRaisesRegex(delivery.CandidateError, 'Missing capsule class'):
            self.verify(header(), None)
