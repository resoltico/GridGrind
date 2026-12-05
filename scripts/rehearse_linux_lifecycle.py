#!/usr/bin/env python3
"""Build and exercise an exact checkout Linux package without a release role."""

import argparse
from pathlib import Path
import subprocess
import sys
import zipfile

from portable_archive import PINS_FILE, ROOT, VENDOR, fetch_pinned_asset
from portable_linux import TARGETS
from portable_targets import asset_names
from release_candidate import COMMIT, digest, require, sha_file


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--jar-stage', type=Path, required=True)
    parser.add_argument('--jar-sha256', required=True, help='Trusted measured JAR digest from the producing job')
    parser.add_argument('--source-commit', required=True, help='Exact checkout of the producing job')
    parser.add_argument('--target', choices=TARGETS, required=True)
    parser.add_argument('--image', required=True)
    parser.add_argument('--workbook-image', help='Native compiler and font fixture for workbook rehearsal')
    parser.add_argument('--work', type=Path, required=True)
    args = parser.parse_args()
    require(COMMIT.fullmatch(args.source_commit)
            and subprocess.check_output(['git', 'rev-parse', 'HEAD'], cwd=ROOT, text=True, timeout=30).strip()
            == args.source_commit, 'The rehearsal checkout differs from the producing job')
    jar = args.jar_stage / 'gridgrind.jar'
    jar_sha = digest(args.jar_sha256)
    require(sha_file(jar) == jar_sha
            and (args.jar_stage / 'SHA256SUMS').read_text().split() == [jar_sha[7:], 'gridgrind.jar'],
            'The rehearsal JAR differs from the producing job')
    with zipfile.ZipFile(jar) as bundle:
        versions = [line.removeprefix('Implementation-Version: ')
                    for line in bundle.read('META-INF/MANIFEST.MF').decode().splitlines()
                    if line.startswith('Implementation-Version: ')]
    require(len(versions) == 1, 'Expected one implementation version from the rehearsal JAR')
    version = versions[0]
    args.work.mkdir()
    vendor = args.work / 'vendor'
    assets = args.work / 'assets'
    vendor.mkdir()
    assets.mkdir()
    pins = VENDOR['runtime_pins'](PINS_FILE)
    prefix = TARGETS[args.target][0]
    for kind, size in (('', int(pins[prefix + 'BYTES'])), ('METADATA_', 1024**2), ('CHECKSUM_', 1024)):
        fetch_pinned_asset(pins[prefix + kind + 'URL'], pins[prefix + kind + 'SHA256'], size, vendor)
    archive_name, helper_name = asset_names(version, args.target)
    archive = assets / archive_name
    helper = assets / helper_name
    command = [sys.executable, '-B', 'scripts/portable_linux.py']
    inputs = ['--target', args.target, '--version', version, '--jar', str(jar), '--jar-sha256', jar_sha[7:],
              '--vendor-dir', str(vendor), '--archive', str(archive)]
    subprocess.run([*command, 'build', *inputs], check=True, timeout=300)
    archive_sha = sha_file(archive)
    subprocess.run([*command, 'installer', *inputs, '--archive-sha256', archive_sha[7:], '--installer', str(helper)],
                   check=True, timeout=300)
    installer_sha = sha_file(helper)
    subprocess.run([sys.executable, '-B', 'scripts/qualify_linux_lifecycle.py', '--jar', str(jar), '--version', version,
                    '--target', args.target, '--assets', str(assets), '--jar-sha256', jar_sha,
                    '--archive-sha256', archive_sha, '--installer-sha256', installer_sha,
                    '--image', args.image, '--output', str(args.work / 'evidence')], check=True, timeout=300)
    if args.workbook_image:
        subprocess.run([sys.executable, '-B', 'scripts/qualify_linux_workbooks.py', '--jar', str(jar),
                        '--rehearsal-version', version, '--source-commit', args.source_commit,
                        '--target', args.target, '--assets', str(assets), '--jar-sha256', jar_sha,
                        '--archive-sha256', archive_sha, '--installer-sha256', installer_sha,
                        '--image', args.workbook_image, '--output', str(args.work / 'workbooks')],
                       check=True, timeout=600)


if __name__ == '__main__':
    main()
