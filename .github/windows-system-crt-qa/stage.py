"""Prepare a vendor runtime and an offline QA package without bundling Microsoft DLLs."""

import json
import os
from pathlib import Path
import runpy
import shutil
import subprocess
import sys
from urllib.parse import quote
import zipfile


ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'scripts'))
from windows_redist_preflight import CRT_NAME

MODULE = ROOT / 'release/portable-windows/archive'
QUALIFIER = runpy.run_path(str(MODULE / 'qualify_workbook.py'))
sha256 = QUALIFIER['sha256']


def stage(root, jar_stage, arch):
    target, vendor_arch, size, expected = QUALIFIER['VENDOR'][arch]
    jar = jar_stage / 'gridgrind.jar'
    jar_sha = sha256(jar)
    if (jar_stage / 'SHA256SUMS').read_text().split() != [jar_sha, 'gridgrind.jar']:
        raise ValueError('Retained GridGrind JAR differs')
    with zipfile.ZipFile(jar) as app:
        version, = [line.removeprefix('Implementation-Version: ')
                    for line in app.read('META-INF/MANIFEST.MF').decode().splitlines()
                    if line.startswith('Implementation-Version: ')]
    version_tag = QUALIFIER['LIBERICA_TAG']
    vendor_name = f'bellsoft-jre{version_tag}-windows-{vendor_arch}.zip'
    vendor = root / vendor_name
    QUALIFIER['download'](f'https://github.com/bell-sw/Liberica/releases/download/{quote(version_tag, safe="")}/'
                          f'{quote(vendor_name, safe="")}', vendor, size, expected)
    with zipfile.ZipFile(vendor) as archive:
        archive.extractall(root / 'vendor')
    vendor.unlink()
    package = root / f'gridgrind-{version}'
    (package / 'bin').mkdir(parents=True)
    (package / 'lib').mkdir()
    runtime = package / 'runtime'
    (root / 'vendor' / 'jre-27.0.1.1').rename(runtime)
    launcher_digests = {name: sha256(runtime / name) for name in ('bin/java.exe', 'bin/server/jvm.dll')}
    removed = [path for path in runtime.rglob('*') if path.is_file() and CRT_NAME.fullmatch(path.name.lower())]
    if not removed:
        raise ValueError('Expected app-local Microsoft files in the original vendor runtime')
    for path in removed:
        path.unlink()
    if launcher_digests != {name: sha256(runtime / name) for name in launcher_digests}:
        raise ValueError('The lab altered the Java launcher or VM')
    print(f'Removed {len(removed)} Microsoft DLLs from the private lab copy')
    shutil.copyfile(jar, package / 'lib/gridgrind.jar')
    subprocess.run(['go', 'build', '-trimpath', '-o', str(package / 'bin/gridgrind.exe'), './cmd/gridgrind'],
                   cwd=MODULE, check=True, timeout=120)
    zipped = root / f'gridgrind-{version}-{target}.zip'
    QUALIFIER['pack'](package, zipped)
    pins = json.dumps({'target': target, 'version': version, 'bytes': zipped.stat().st_size,
                       'archiveSha256': sha256(zipped), 'jarSha256': jar_sha}, separators=(',', ':'))
    installer = root / 'installer.exe'
    subprocess.run(['go', 'build', '-trimpath', '-ldflags', f"-X 'main.packagePins={pins}'", '-o', str(installer), '.'],
                   cwd=MODULE, check=True, timeout=120)
    (root / 'paths.json').write_text(json.dumps({'archive': str(zipped), 'installer': str(installer),
                                                'package': str(package), 'java': str(runtime/'bin/java.exe')}))


def workbook(root):
    paths = json.loads((root / 'paths.json').read_text())
    subprocess.run(['go', 'test', '-count=1', '-v', '-run', '^TestSealedWorkbook$', '.'], cwd=MODULE,
                   check=True, timeout=180, env={**os.environ, 'GRIDGRIND_QUALIFIED_ARCHIVE': paths['archive'],
                        'GRIDGRIND_QUALIFIED_INSTALLER': paths['installer'], 'GRIDGRIND_QUALIFIED_PACKAGE': paths['package']})


if __name__ == '__main__':
    if sys.argv[1] == 'stage':
        stage(Path(sys.argv[2]), Path(sys.argv[3]), sys.argv[4])
    else:
        workbook(Path(sys.argv[2]))
