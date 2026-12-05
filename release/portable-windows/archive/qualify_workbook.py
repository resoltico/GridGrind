"""Compare installed and direct workbook execution on a native Windows runner."""

from hashlib import file_digest
import json
import os
from pathlib import Path
import shutil
import stat
import subprocess
import sys
import tempfile
from urllib.parse import quote
import zipfile


LIBERICA_TAG = '27.0.1.1+5'
VENDOR = {
    'amd64': ('windows-x64', 'amd64', 78935305, '5f7e20eb44677010fd05eb6d57f450454b4ae8fee9c1f7e61f0ecb1c60d1ad2d'),
    'arm64': ('windows-arm64', 'aarch64', 43812876, '6e575cd9191fb3b4257d10307a22f63b2aa54911fecb1d09ef5cba1270ba69ee'),
}


def sha256(path):
    with path.open('rb') as stream:
        return file_digest(stream, 'sha256').hexdigest()


def download(url, output, size, expected):
    subprocess.run(['curl.exe', '-q', '--proto', '=https', '--proto-redir', '=https', '-fLsS',
                    '--retry', '2', '--max-time', '60', '--max-filesize', str(size), '-o', str(output), url],
                   check=True, timeout=215)
    if output.stat().st_size != size or sha256(output) != expected:
        raise ValueError(f'Length or SHA-256 differs for {output.name}')


def pack(package, output):
    with zipfile.ZipFile(output, 'x', allowZip64=False) as archive:
        for item in (package, *sorted(package.rglob('*'))):
            name = item.relative_to(package.parent).as_posix()
            if item.is_dir():
                entry = zipfile.ZipInfo(name + '/')
                entry.create_system = 3
                entry.external_attr = (stat.S_IFDIR | 0o755) << 16 | 0x10
                archive.writestr(entry, b'')
            else:
                entry = zipfile.ZipInfo(name)
                entry.create_system = 3
                entry.external_attr = (stat.S_IFREG | 0o644) << 16
                entry.file_size = item.stat().st_size
                with item.open('rb') as source, archive.open(entry, 'w') as destination:
                    shutil.copyfileobj(source, destination)


def main():
    retained = Path(sys.argv[1])
    jar = retained / 'gridgrind.jar'
    jar_sha = sha256(jar)
    if (retained / 'SHA256SUMS').read_text().split() != [jar_sha, 'gridgrind.jar']:
        raise ValueError('The retained qualification JAR SHA-256 differs')
    with zipfile.ZipFile(jar) as app:
        versions = [line.removeprefix('Implementation-Version: ')
                    for line in app.read('META-INF/MANIFEST.MF').decode().splitlines()
                    if line.startswith('Implementation-Version: ')]
    if len(versions) != 1:
        raise ValueError('The retained JAR needs one implementation version')
    version = versions[0]
    arch = subprocess.check_output(['go', 'env', 'GOARCH'], text=True).strip()
    target, vendor_arch, size, expected = VENDOR[arch]
    with tempfile.TemporaryDirectory(prefix='gridgrind-native-workbook-') as scratch:
        root = Path(scratch)
        vendor_name = f'bellsoft-jre{LIBERICA_TAG}-windows-{vendor_arch}.zip'
        vendor = root / vendor_name
        download(f'https://github.com/bell-sw/Liberica/releases/download/{quote(LIBERICA_TAG, safe="")}/'
                 f'{quote(vendor_name, safe="")}', vendor, size, expected)
        # This archive's exact vendor bytes were pinned above. It is not the
        # untrusted GridGrind ZIP consumed by the sealed installer.
        with zipfile.ZipFile(vendor) as archive:
            archive.extractall(root / 'vendor')
        package = root / f'gridgrind-{version}'
        (package / 'bin').mkdir(parents=True)
        (package / 'lib').mkdir()
        (root / 'vendor' / 'jre-27.0.1.1').rename(package / 'runtime')
        shutil.copyfile(jar, package / 'lib' / 'gridgrind.jar')
        subprocess.run(['go', 'build', '-trimpath', '-o', str(package / 'bin' / 'gridgrind.exe'), './cmd/gridgrind'],
                       check=True, timeout=120)
        packaged = root / f'gridgrind-{version}-{target}.zip'
        pack(package, packaged)
        pins = json.dumps({'target': target, 'version': version, 'bytes': packaged.stat().st_size,
                           'archiveSha256': sha256(packaged), 'jarSha256': jar_sha}, separators=(',', ':'))
        installer = root / 'installer.exe'
        subprocess.run(['go', 'build', '-trimpath', '-ldflags', f"-X 'main.packagePins={pins}'", '-o', str(installer), '.'],
                       check=True, timeout=120)
        subprocess.run(['go', 'test', '-count=1', '-v', '-run', '^TestSealedWorkbook$', '.'], check=True, timeout=120,
                       env={**os.environ, 'GRIDGRIND_QUALIFIED_INSTALLER': str(installer),
                            'GRIDGRIND_QUALIFIED_ARCHIVE': str(packaged),
                            'GRIDGRIND_QUALIFIED_PACKAGE': str(package)})


if __name__ == '__main__':
    main()
