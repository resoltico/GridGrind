"""Prepare a source-built runtime and an offline QA package without bundling Microsoft DLLs."""

import json
import os
from pathlib import Path, PurePosixPath
import runpy
import subprocess
import sys
import zipfile


ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'scripts'))
from windows_redist_preflight import CRT_NAME

MODULE = ROOT / 'release/portable-windows/archive'
QUALIFIER = runpy.run_path(str(MODULE / 'qualify_workbook.py'))
sha256 = QUALIFIER['sha256']


def stage(root, jar_stage, arch, build_root):
    target = QUALIFIER['VENDOR'][arch][0]
    jar = jar_stage / 'gridgrind.jar'
    jar_sha = sha256(jar)
    if (jar_stage / 'SHA256SUMS').read_text().split() != [jar_sha, 'gridgrind.jar']:
        raise ValueError('Retained GridGrind JAR differs')
    with zipfile.ZipFile(jar) as app:
        version, = [line.removeprefix('Implementation-Version: ')
                    for line in app.read('META-INF/MANIFEST.MF').decode().splitlines()
                    if line.startswith('Implementation-Version: ')]
    runtime = build_root / 'runtime'
    binary_paths = ('bin/java.exe', 'bin/server/jvm.dll', 'lib/modules')
    hashes = {name: sha256(runtime / name) for name in binary_paths}
    removed = [path for path in runtime.rglob('*') if path.is_file() and CRT_NAME.fullmatch(path.name.lower())]
    if not removed:
        raise ValueError('The source-built runtime carried no recognized app-local Microsoft files')
    for path in removed:
        path.unlink()
    if hashes != {name: sha256(runtime / name) for name in binary_paths}:
        raise ValueError('The lab altered the Java launcher, VM or module image')
    print(f'Removed {len(removed)} Microsoft DLLs from the verified source-built JRE', flush=True)
    installer, archive, package = QUALIFIER['openjdk_package'](root, build_root, target, version, jar, jar_sha)
    with zipfile.ZipFile(archive) as sealed:
        if any(CRT_NAME.fullmatch(PurePosixPath(name).name.lower()) for name in sealed.namelist()):
            raise ValueError('Microsoft runtime file in the sealed source-built test package')
    (root / 'paths.json').write_text(json.dumps({'archive': str(archive), 'installer': str(installer),
                                                'package': str(package), 'java': str(package / 'runtime/bin/java.exe')}))


def workbook(root):
    paths = json.loads((root / 'paths.json').read_text())
    subprocess.run(['go', 'test', '-count=1', '-v', '-run', '^TestSealedWorkbook$', '.'], cwd=MODULE,
                   check=True, timeout=180, env={**os.environ, 'GRIDGRIND_QUALIFIED_ARCHIVE': paths['archive'],
                        'GRIDGRIND_QUALIFIED_INSTALLER': paths['installer'], 'GRIDGRIND_QUALIFIED_PACKAGE': paths['package']})


if __name__ == '__main__':
    if sys.argv[1] == 'stage':
        stage(Path(sys.argv[2]), Path(sys.argv[3]), sys.argv[4], Path(sys.argv[5]))
    else:
        workbook(Path(sys.argv[2]))
