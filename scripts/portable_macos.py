#!/usr/bin/env python3
"""Assemble or verify an isolated Apple Silicon portable candidate from retained inputs."""

import argparse
import gzip
import hashlib
import json
import os
from pathlib import Path
import platform
import re
import runpy
import shutil
import stat
import subprocess
import sys
import tarfile
import tempfile
import zipfile
from urllib.parse import quote

ROOT = Path(__file__).resolve().parents[1]
PORTABLE = ROOT / 'release/portable-macos'
PINS_FILE = ROOT / 'release/container-runtime.properties'
VENDOR = runpy.run_path(str(ROOT / 'scripts/prepare-container-sources.py'))
SCHEMA = 'gridgrind-portable-macos-arm64-1'
INSTALLER = 'install-gridgrind-macos-arm64.sh'
RECEIPT = 'portable-candidate.json'
VERSION = re.compile(r'[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9]+(?:[.+-][A-Za-z0-9]+)*)?')
SHA = re.compile(r'[a-f0-9]{64}')
COMPONENT = re.compile(r'[A-Za-z0-9_+.-]+')
MAX_MEMBERS = 4096
MAX_BYTES = 1024**3


def require(condition, message):
    if not condition:
        raise ValueError(message)


def encoded(data):
    return (json.dumps(data, sort_keys=True, separators=(',', ':'), ensure_ascii=True) + '\n').encode('ascii')


def digest(path):
    with path.open('rb') as stream:
        return hashlib.file_digest(stream, 'sha256').hexdigest()


def check_file(path, expected=None, size=None):
    require(path.is_file() and not path.is_symlink(), f'Required regular input is missing: {path}')
    require(path.stat().st_size <= MAX_BYTES and (size is None or path.stat().st_size == size),
            f'Unexpected input size: {path}')
    actual = digest(path)
    require(expected is None or actual == expected, f'SHA-256 differs: {path}')
    return actual


def freeze_input(source, destination, expected, limit, exact_size=None):
    require(source.is_file() and not source.is_symlink(), f'Required regular input is missing: {source}')
    with os.fdopen(os.open(source, os.O_RDONLY | os.O_NONBLOCK | os.O_NOFOLLOW), 'rb') as current:
        info = os.fstat(current.fileno())
        require(stat.S_ISREG(info.st_mode) and info.st_size <= limit, f'Unexpected input size or type: {source}')
        remaining = limit + 1
        with destination.open('xb') as frozen:
            while remaining:
                chunk = current.read(min(remaining, 1024 * 1024))
                if not chunk:
                    break
                frozen.write(chunk)
                remaining -= len(chunk)
    require(remaining, f'Input grew beyond the staging limit: {source}')
    check_file(destination, expected, exact_size)
    return destination


def archive_members(archive, root, vendor=False):
    """Accept only ordered USTAR-compatible ordinary nodes with explicit directory parents."""
    directories = set()
    names = set()
    total = 0
    members = []
    while True:
        header = archive.read(512)
        require(len(header) == 512, 'Truncated archive header')
        if header == bytes(512):
            break
        require(header[156:157] in (tarfile.DIRTYPE, tarfile.REGTYPE)
                and header[257:265] in (tarfile.POSIX_MAGIC, tarfile.GNU_MAGIC),
                'Archive extension, hidden record or special node is unsupported')
        member = tarfile.TarInfo.frombuf(header, 'ascii', 'strict')
        raw_name = header[:100].partition(b'\0')[0]
        if header[257:265] == tarfile.POSIX_MAGIC:
            prefix = header[345:500].partition(b'\0')[0]
            if prefix:
                raw_name = prefix + b'/' + raw_name
        canonical_name = member.name.encode('ascii')
        require(raw_name == canonical_name or (member.isdir() and raw_name == canonical_name + b'/'),
                'Archive member name is not canonical')
        parts = member.name.split('/')
        require(len(member.name) <= 240 and len(parts) <= 32 and parts[0] == root
                and all(COMPONENT.fullmatch(part) and part not in {'.', '..'} for part in parts),
                f'Unsafe archive name: {member.name!r}')
        require(member.name.lower() not in names, f'Duplicate or aliased archive member: {member.name}')
        require(not member.linkname and ((member.isdir() and member.size == 0)
                or (member.isfile() and len(parts) > 1 and member.size >= 0)), f'Unsupported archive node: {member.name}')
        require(len(parts) == 1 or '/'.join(parts[:-1]) in directories,
                f'Archive member has no preceding directory parent: {member.name}')
        modes = {0o755} if member.isdir() else {0o444, 0o644, 0o755}
        require(member.mode in modes or (vendor and member.isdir() and member.mode == 0o2755),
                f'Unsupported archive mode: {member.name}')
        total += member.size
        require(len(members) < MAX_MEMBERS and total <= MAX_BYTES, 'Archive exceeds its inventory limits')
        names.add(member.name.lower())
        if member.isdir():
            directories.add(member.name)
        member.offset_data = archive.tell()
        members.append(member)
        archive.seek(((member.size + 511) // 512) * 512, 1)
    require(root in directories and len(members) > 1, 'Expected one populated archive root')
    # Reject hidden members after a premature zero block and bound decompression of padding.
    padding = archive.read(tarfile.RECORDSIZE - 511)
    require(512 <= len(padding) <= tarfile.RECORDSIZE - 512 and not any(padding), 'Invalid archive end or padding')
    return members


def extract(path, destination, root, vendor=False):
    """Validate every header first, then extract just the approved ordinary file bytes."""
    with gzip.open(path, 'rb') as archive:
        members = archive_members(archive, root, vendor)
        for member in members:
            target = destination / member.name
            if member.isdir():
                target.mkdir()
                target.chmod(0o755)
            else:
                archive.seek(member.offset_data)
                with target.open('xb') as output:
                    remaining = member.size
                    while remaining:
                        chunk = archive.read(min(remaining, 1024 * 1024))
                        require(chunk, 'Truncated archive payload')
                        output.write(chunk)
                        remaining -= len(chunk)
                target.chmod(member.mode)
    return destination / root


def vendor_inputs(directory, destination):
    pins = VENDOR['runtime_pins'](PINS_FILE)
    version = pins['TEMURIN_VERSION']
    filename = f'OpenJDK27U-jre_aarch64_mac_hotspot_{version.replace("+", "_")}.tar.gz'
    url = ('https://github.com/adoptium/temurin27-binaries/releases/download/'
           f'{quote("jdk-" + version, safe="")}/{filename}')
    prefix = 'TEMURIN_MAC_ARM64_'
    inputs = destination / 'vendor-inputs'
    inputs.mkdir()
    size = int(pins[prefix + 'BYTES'])
    require(0 < size <= MAX_BYTES, 'Invalid approved vendor archive size')
    for key, suffix, limit in (('', '', size), ('METADATA_', '.json', 1024 * 1024),
                               ('CHECKSUM_', '.sha256.txt', 1024)):
        require(pins[prefix + key + 'URL'] == url + suffix, 'macOS JRE URL disagrees with the approved tuple')
        freeze_input(directory / (filename + suffix), inputs / (filename + suffix),
                     pins[prefix + key + 'SHA256'], limit, size if not key else None)
    checksum = (inputs / (filename + '.sha256.txt')).read_bytes().split()
    require(checksum == [pins[prefix + 'SHA256'].encode(), filename.encode()], 'Vendor checksum disagrees')
    metadata = json.loads((inputs / (filename + '.json')).read_bytes())
    require(metadata.get('os') == 'mac' and metadata.get('arch') == 'aarch64'
            and metadata.get('binary_type') == 'jre', 'Vendor metadata has the wrong platform or image type')
    VENDOR['verify_vendor_build_metadata'](metadata, pins, pins[prefix + 'SHA256'])
    jre = extract(inputs / filename, destination, 'jdk-' + version + '-jre', vendor=True)
    home = jre / 'Contents/Home'
    identity = VENDOR['release_properties']((home / 'release').read_text())
    expected = {'IMPLEMENTOR': 'Eclipse Adoptium', 'IMPLEMENTOR_VERSION': 'Temurin-' + version,
                'JAVA_RUNTIME_VERSION': version, 'OS_NAME': 'Darwin', 'OS_ARCH': 'aarch64', 'IMAGE_TYPE': 'JRE',
                'BUILD_SOURCE': 'git:' + pins['TEMURIN_BUILD_COMMIT']}
    source = identity.get('SOURCE', '').rsplit(':', 1)[-1]
    require(all(identity.get(key) == value for key, value in expected.items())
            and re.fullmatch(r'[a-f0-9]{12,40}', source) and pins['TEMURIN_SOURCE_COMMIT'].startswith(source),
            'Java bundle does not match the approved platform and source/build tuple')
    verify_signature(jre)
    return jre, {'version': version, 'archiveSha256': pins[prefix + 'SHA256'],
                 'metadataSha256': pins[prefix + 'METADATA_SHA256'], 'checksumSha256': pins[prefix + 'CHECKSUM_SHA256'],
                 'sourceCommit': pins['TEMURIN_SOURCE_COMMIT'], 'buildCommit': pins['TEMURIN_BUILD_COMMIT']}


def verify_signature(bundle):
    require(all((bundle / path).is_file() for path in ('Contents/Info.plist', 'Contents/_CodeSignature/CodeResources',
                'Contents/Home/bin/java', 'Contents/Home/NOTICE')) and (bundle / 'Contents/Home/legal').is_dir(),
            'Vendor bundle, signature material or notices are missing')
    java = bundle / 'Contents/Home/bin/java'
    require(subprocess.check_output(['/usr/bin/lipo', '-archs', java], text=True, timeout=30).strip() == 'arm64',
            'Bundled Java is not Apple Silicon')
    subprocess.run(['/usr/bin/codesign', '--verify', '--deep', '--strict', bundle], check=True, timeout=60)


def inventory(root):
    records = {}
    for path in sorted(root.rglob('*')):
        name = path.relative_to(root).as_posix()
        info = path.lstat()
        mode = stat.S_IMODE(info.st_mode)
        if stat.S_ISDIR(info.st_mode):
            records[name] = ['d', mode]
        else:
            require(stat.S_ISREG(info.st_mode) and info.st_nlink == 1, f'Unsupported image node: {name}')
            records[name] = ['f', mode, info.st_size, digest(path)]
    return records


def retained_legal(jar, version, destination):
    destination.mkdir()
    with zipfile.ZipFile(jar) as archive:
        manifest = archive.getinfo('META-INF/MANIFEST.MF')
        require(manifest.file_size <= 256 * 1024, 'Retained JAR manifest exceeds its limit')
        headers = archive.read(manifest).decode('utf-8').splitlines()
        require([line for line in headers if line.startswith('Implementation-Version: ')]
                == ['Implementation-Version: ' + version], 'Retained JAR release version differs')
        legal = [item for item in archive.infolist() if item.filename.startswith('licenses/') and not item.is_dir()]
        require(0 < len(legal) <= 64, 'Expected the release JAR legal inventory')
        names = set()
        for item in legal:
            name = item.filename.removeprefix('licenses/')
            require(COMPONENT.fullmatch(name) and name not in {'.', '..'} and name.lower() not in names
                    and item.file_size <= 1024 * 1024, 'Invalid retained JAR legal entry')
            (destination / name).write_bytes(archive.read(item))
            names.add(name.lower())
    require({'license', 'project-notice.md', 'notice'} <= names, 'Retained JAR legal material is incomplete')
    return destination


def expected_image(jre, jar, legal):
    records = {name: ['d', 0o755] for name in ('bin', 'lib', 'legal', 'runtime')}
    records.update({'runtime/' + name: entry for name, entry in inventory(jre).items()})
    files = {'bin/gridgrind': (PORTABLE / 'gridgrind', 0o755), 'lib/gridgrind.jar': (jar, 0o644)}
    files.update({'legal/' + path.name: (path, 0o644) for path in legal.iterdir()})
    records.update({name: ['f', mode, source.stat().st_size, digest(source)] for name, (source, mode) in files.items()})
    return records, files


def make_archive(image, output):
    def normalize(member):
        member.uid = member.gid = member.mtime = 0
        member.uname = member.gname = ''
        return member

    with output.open('xb') as target, gzip.GzipFile(filename='', fileobj=target, mode='wb', mtime=0) as compressed:
        with tarfile.open(fileobj=compressed, mode='w', format=tarfile.USTAR_FORMAT) as archive:
            archive.add(image, arcname=image.name, filter=normalize)


def script_bytes(archive):
    text = (PORTABLE / 'installer.pl').read_text()
    marker = '# PACKAGE PINS'
    require(text.count(marker) == 1, 'Installer template has no unique pin location')
    return text.replace(marker, 'my $pins = $json->decode(<<\'PACKAGE_PINS\');\n'
                        + encoded(archive).decode() + 'PACKAGE_PINS').encode()


def package_facts(archive, extracted, version, jar_sha):
    return {'schema': SCHEMA, 'version': version, 'archiveBytes': archive.stat().st_size,
            'archiveSha256': digest(archive), 'jarSha256': jar_sha,
            'manifestSha256': digest(extracted / 'manifest')}


def verify_image(archive, destination, root, expected, manifest):
    image = extract(archive, destination, root)
    header = image / 'manifest'
    require(header.is_file() and header.read_bytes() == encoded(manifest), 'Portable manifest does not match')
    actual = inventory(image)
    require(actual.pop('manifest')[:2] == ['f', 0o644] and actual == expected, 'Portable inventory does not match')
    verify_signature(image / 'runtime')
    return image


def candidate(args):
    require(platform.system() == 'Darwin' and platform.machine() == 'arm64'
            and subprocess.check_output(['/usr/sbin/sysctl', '-n', 'sysctl.proc_translated']).strip() == b'0',
            'Portable candidates require native Apple Silicon macOS')
    require(len(args.version) <= 64 and VERSION.fullmatch(args.version) and SHA.fullmatch(args.jar_sha256),
            'Use a canonical release version and a trusted lowercase JAR SHA-256')
    if args.action == 'verify':
        require(args.receipt_sha256 and SHA.fullmatch(args.receipt_sha256),
                'Verification requires the trusted candidate receipt SHA-256')
        receipt_path = args.output / RECEIPT
        check_file(receipt_path, args.receipt_sha256)
        require(receipt_path.stat().st_size <= 16 * 1024, 'Invalid candidate receipt size')
        confirmed = json.loads(receipt_path.read_bytes())
        require(confirmed['archive'] == f'gridgrind-{args.version}-macos-arm64.tar.gz'
                and confirmed['installer'] == INSTALLER and confirmed['package']['jarSha256'] == args.jar_sha256,
                'Candidate receipt differs from the requested version and retained JAR')
        check_file(args.output / confirmed['archive'], confirmed['package']['archiveSha256'],
                   confirmed['package']['archiveBytes'])
        check_file(args.output / INSTALLER, confirmed['installerSha256'])
    else:
        require(args.receipt_sha256 is None, 'A candidate has no receipt until it has been built')
    root = 'gridgrind-' + args.version
    archive_name = root + '-macos-arm64.tar.gz'
    if args.action == 'build':
        require(not os.path.lexists(args.output), 'Choose a new candidate output directory')
    args.output = args.output.resolve()
    with tempfile.TemporaryDirectory(prefix='gridgrind-portable-') as scratch:
        scratch = Path(scratch)
        jar_sha = args.jar_sha256
        jar = freeze_input(args.jar, scratch / 'retained.jar', jar_sha, MAX_BYTES)
        legal = retained_legal(jar, args.version, scratch / 'retained-legal')
        jre, runtime = vendor_inputs(args.vendor_dir, scratch)
        expected, files = expected_image(jre, jar, legal)
        manifest = {'schema': SCHEMA, 'version': args.version, 'jarSha256': jar_sha, 'entries': expected}
        bundle = args.output
        if args.action == 'build':
            image = scratch / root
            image.mkdir(mode=0o755)
            image.chmod(0o755)
            jre.rename(image / 'runtime')
            for name in ('bin', 'legal', 'lib'):
                (image / name).mkdir()
                (image / name).chmod(0o755)
            for name, (source, mode) in files.items():
                shutil.copyfile(source, image / name)
                (image / name).chmod(mode)
            (image / 'manifest').write_bytes(encoded(manifest))
            (image / 'manifest').chmod(0o644)
            bundle = scratch / 'candidate'
            bundle.mkdir()
            make_archive(image, bundle / archive_name)
        archive = bundle / archive_name
        check_file(archive)
        transported = scratch / 'transported'
        transported.mkdir()
        image = verify_image(archive, transported, root, expected, manifest)
        facts = package_facts(archive, image, args.version, jar_sha)
        installer = script_bytes(facts)
        receipt = encoded({'package': facts, 'archive': archive_name, 'installer': INSTALLER,
                           'installerSha256': hashlib.sha256(installer).hexdigest(), 'runtime': runtime})
        if args.action == 'build':
            (bundle / INSTALLER).write_bytes(installer)
            (bundle / INSTALLER).chmod(0o755)
            (bundle / RECEIPT).write_bytes(receipt)
            with tempfile.TemporaryDirectory(prefix='.gridgrind-output-', dir=args.output.parent) as output_stage:
                staged = Path(output_stage) / 'candidate'
                shutil.copytree(bundle, staged)
                require(not os.path.lexists(args.output), 'Candidate output path became occupied')
                staged.rename(args.output)
        else:
            require(check_file(bundle / INSTALLER) == hashlib.sha256(installer).hexdigest(),
                    'Portable installer differs from the verified archive and maintained template')
            require(check_file(bundle / RECEIPT) == hashlib.sha256(receipt).hexdigest(),
                    'Portable candidate receipt differs from the verified release inputs')
        print(receipt.decode(), end='')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=('build', 'verify'))
    parser.add_argument('--version', required=True)
    parser.add_argument('--jar', required=True, type=Path)
    parser.add_argument('--jar-sha256', required=True)
    parser.add_argument('--receipt-sha256', help='Trusted candidate receipt SHA-256 for verify')
    parser.add_argument('--vendor-dir', required=True, type=Path)
    parser.add_argument('--output', required=True, type=Path)
    try:
        candidate(parser.parse_args())
    except (OSError, ValueError, EOFError, KeyError, TypeError, tarfile.TarError, zipfile.BadZipFile, subprocess.SubprocessError) as error:
        parser.exit(1, f'{error}\n')


if __name__ == '__main__':
    main()
