"""Independent fixtures for the Windows rehearsal package trust boundary."""

import hashlib
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import portable_pair
import portable_windows as windows


class WindowsPackageTest(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.commit = 'e' * 40
        self.version = '1.2.3'
        self.target = 'windows-arm64'
        self.jar = self.root / 'gridgrind.jar'
        with zipfile.ZipFile(self.jar, 'w') as archive:
            archive.writestr('META-INF/MANIFEST.MF', f'Implementation-Version: {self.version}\n')
            for name in ('LICENSE', 'NOTICE', 'PROJECT-NOTICE.md'):
                archive.writestr('licenses/' + name, f'GridGrind fixture {name}')
        self.jar_sha = self.hash(self.jar)
        self.runtime = self.root / 'runtime'
        files = {
            'release': f'SOURCE=".:git:{self.commit}"\nOS_NAME="Windows"\nOS_ARCH="aarch64"\nJAVA_RUNTIME_VERSION="27-fixture"\n',
            'bin/java.exe': 'java fixture', 'bin/server/jvm.dll': 'JVM fixture',
            'conf/Zulu': 'uppercase directory-order witness', 'conf/alpha': 'lowercase directory-order witness',
            'legal/java.base/LICENSE': 'vendor license fixture',
            'legal/java.base/ADDITIONAL_LICENSE_INFO': 'vendor notice fixture',
            'legal/java.base/ASSEMBLY_EXCEPTION': 'vendor exception fixture',
        }
        for name, value in files.items():
            path = self.runtime / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(value.encode())
        self.runtime_input = self.input()
        self.enterContext(patch.object(windows, 'go_tool', return_value=(['go'], {})))
        self.builder = self.enterContext(patch.object(windows, 'win_build', side_effect=self.fake_build))
        self.transport = self.enterContext(patch.object(windows, 'verify_transport'))

    @staticmethod
    def hash(path):
        return hashlib.sha256(path.read_bytes()).hexdigest()

    def input(self, source=None):
        rows = {path.relative_to(self.runtime).as_posix(): (path.stat().st_size, self.hash(path)) if path.is_file() else None
                for path in self.runtime.rglob('*')}
        rows['.'] = None
        contents = json.dumps(rows, sort_keys=True, separators=(',', ':')).encode()
        return windows.RuntimeInput(self.runtime, source or self.commit, hashlib.sha256(contents).hexdigest())

    @staticmethod
    def fake_build(_tool, target, output, source, *flags):
        output.write_bytes(json.dumps([target, source, *flags]).encode())

    def build(self, output='assets', runtime=None):
        folder = self.root / output
        result = windows.build(self.target, self.version, self.jar, self.jar_sha, runtime or self.runtime_input, folder)
        return folder / result['archive'], folder / result['installer']['name'], result

    def validate(self, archive, installer, archive_sha=None, trust_runtime=True):
        work = Path(self.enterContext(tempfile.TemporaryDirectory(dir=self.root)))
        return portable_pair.verify_pair(self.target, self.version, archive, archive_sha or self.hash(archive),
                                         installer, self.jar, self.jar_sha, self.root, work,
                                         windows_runtime=self.runtime_input if trust_runtime else None)

    def test_exact_package_and_helper_use_the_approved_inputs(self):
        archive, installer, result = self.build()
        self.assertEqual(self.validate(archive, installer), result)
        self.assertEqual(result['role'], 'windows-package-rehearsal')
        self.assertEqual(result['runtime']['sourceCommit'], self.commit)
        self.assertEqual(self.transport.call_count, 2)
        self.assertEqual(self.builder.call_count, 4)
        root = f'gridgrind-{self.version}'
        with zipfile.ZipFile(archive) as package:
            names = package.namelist()
            directory = root + '/runtime/conf/'
            self.assertLess(names.index(directory), names.index(directory + 'Zulu'))
            self.assertLess(names.index(directory + 'Zulu'), names.index(directory + 'alpha'))
            self.assertEqual(package.read(root + '/lib/gridgrind.jar'), self.jar.read_bytes())
            self.assertEqual(package.read(root + '/legal/LICENSE'), b'GridGrind fixture LICENSE')
        link_flags = json.loads(installer.read_bytes())[-1]
        self.assertEqual(json.loads(link_flags.split('main.packagePins=', 1)[1][:-1]), {
            'target': self.target, 'version': self.version, 'bytes': archive.stat().st_size,
            'archiveSha256': self.hash(archive), 'jarSha256': self.jar_sha})

    def test_runtime_tampering_refuses_even_if_a_different_package_is_resealed(self):
        (self.runtime / 'conf/alpha').write_bytes(b'different runtime bytes')
        with self.assertRaisesRegex(ValueError, 'runtime inventory differs'):
            self.build()
        self.assertFalse((self.root / 'assets').exists())
        alternate, helper, _ = self.build('other', self.input())
        # Restore the independent authority while retaining the different ZIP and helper.
        (self.runtime / 'conf/alpha').write_bytes(b'lowercase directory-order witness')
        with self.assertRaisesRegex(ValueError, 'differs from the package rebuilt'):
            self.validate(alternate, helper)

    def test_runtime_source_and_installer_must_match_exactly(self):
        with self.assertRaisesRegex(ValueError, 'does not identify the trusted source build'):
            self.build(runtime=self.input('f' * 40))
        archive, installer, _ = self.build()
        installer.write_bytes(b'wrong installer for this otherwise valid package')
        with self.assertRaisesRegex(ValueError, 'input length or SHA-256 differs'):
            self.validate(archive, installer)

    def test_exact_runtime_inventory_cannot_substitute_architecture_or_omit_notices(self):
        release = self.runtime / 'release'
        original = release.read_bytes()
        release.write_bytes(original.replace(b'OS_ARCH="aarch64"', b'OS_ARCH="x86_64"'))
        with self.assertRaisesRegex(ValueError, 'architecture'):
            self.build(runtime=self.input())
        release.write_bytes(original)
        (self.runtime / 'legal/java.base/ASSEMBLY_EXCEPTION').unlink()
        with self.assertRaisesRegex(ValueError, 'Missing or oversized Windows runtime notice'):
            self.build(runtime=self.input())

    def test_build_rejects_recursive_runtime_copy(self):
        output = self.runtime / 'output'
        with self.assertRaisesRegex(ValueError, 'outside the runtime input'):
            windows.build(self.target, self.version, self.jar, self.jar_sha, self.runtime_input, output)
        self.assertEqual(self.input(), self.runtime_input)

    def test_archive_role_needs_canonical_names_sha_and_explicit_rehearsal_authority(self):
        archive, installer, _ = self.build()
        with self.assertRaisesRegex(ValueError, 'Windows package verification is gated'):
            self.validate(archive, installer, trust_runtime=False)
        with self.assertRaisesRegex(ValueError, 'input length or SHA-256 differs'):
            self.validate(archive, installer, archive_sha='f' * 64)
        renamed = installer.with_name('wrong.exe')
        installer.rename(renamed)
        with self.assertRaisesRegex(ValueError, 'Unexpected portable asset names'):
            self.validate(archive, renamed)


if __name__ == '__main__':
    unittest.main()
