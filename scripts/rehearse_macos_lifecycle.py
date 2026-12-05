#!/usr/bin/env python3
"""Run the released-to-current Apple Silicon lifecycle on the native CI baseline."""

import argparse
from pathlib import Path
import subprocess
import sys
import zipfile

from release_candidate import require, sha_file
from release_macos import fetch_portable_runtime, qualify_lifecycle, require_macos_baseline


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--jar-stage', type=Path, required=True)
    parser.add_argument('--work', type=Path, required=True)
    args = parser.parse_args()
    require_macos_baseline()
    jar = args.jar_stage / 'gridgrind.jar'
    digest = sha_file(jar)[7:]
    require((args.jar_stage / 'SHA256SUMS').read_text().split() == [digest, 'gridgrind.jar'],
            'The rehearsal JAR differs from the producing job')
    with zipfile.ZipFile(jar) as bundle:
        versions = [line.removeprefix('Implementation-Version: ')
                    for line in bundle.read('META-INF/MANIFEST.MF').decode().splitlines()
                    if line.startswith('Implementation-Version: ')]
    require(len(versions) == 1, 'Expected one implementation version from the rehearsal JAR')
    args.work.mkdir()
    vendor = fetch_portable_runtime(args.work)
    products = args.work / 'candidate'
    subprocess.run([sys.executable, '-B', 'scripts/portable_macos.py', 'build', '--version', versions[0],
                    '--jar', str(jar), '--jar-sha256', digest, '--vendor-dir', str(vendor),
                    '--output', str(products)], check=True, timeout=300)
    receipt_sha = sha_file(products / 'portable-candidate.json')[7:]
    evidence = args.work / 'evidence'
    evidence.mkdir()
    qualify_lifecycle(products, receipt_sha, args.work, evidence)
    print('Passed the exact v0.79.0-to-candidate lifecycle on native macOS 15.')


if __name__ == '__main__':
    main()
