#!/usr/bin/env python3
"""Qualify and seal the exact retained Linux delivery on native Apple Silicon."""
import argparse
import hashlib
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import urllib.parse
import urllib.request

import portable_archive as archives
import portable_macos as portable
import qualify_macos_lifecycle as lifecycle
from release_candidate import (Github, LINUX_STAGE, PORTABLE_RECEIPT, PORTABLE_SUITE, candidate,
                               canonical, inventory, load_delivery, portable_asset_names, read_json,
                               require, sha_bytes, sha_file, write_json)
from release_delivery import begin
from release_pair import download_role
from release_sources import git, source_projection, working_input_hashes


class HttpsOnly(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, request, fp, code, message, headers, url):
        require(urllib.parse.urlsplit(url).scheme == 'https', 'Vendor download redirects must use HTTPS')
        return super().redirect_request(request, fp, code, message, headers, url)


def fetch(url, expected, limit, destination):
    parsed = urllib.parse.urlsplit(url)
    require(parsed.scheme == 'https' and parsed.netloc == 'github.com', 'Expected a pinned vendor HTTPS asset')
    target = destination / parsed.path.rsplit('/', 1)[-1]
    sha = hashlib.sha256()
    count = 0
    with urllib.request.build_opener(HttpsOnly()).open(url, timeout=60) as response, target.open('xb') as output:
        for block in iter(lambda: response.read(1024 * 1024), b''):
            count += len(block)
            require(count <= limit, 'Vendor asset exceeded its size bound')
            output.write(block)
            sha.update(block)
    require(sha.hexdigest() == expected, 'Vendor asset differs from the committed pin')
    return target


def fetch_portable_runtime(work):
    pins = archives.VENDOR['runtime_pins'](archives.PINS_FILE)
    key = 'TEMURIN_MAC_ARM64'
    vendor = work / 'vendor'
    vendor.mkdir()
    for suffix, limit in (('', int(pins[key+'_BYTES'])), ('_METADATA', 1024**2), ('_CHECKSUM', 1024)):
        fetch(pins[key+suffix+'_URL'], pins[key+suffix+'_SHA256'], limit, vendor)
    return vendor


def fetch_runtimes(work):
    pins = archives.VENDOR['runtime_pins'](archives.PINS_FILE)
    key = 'TEMURIN_MAC_ARM64'
    vendor = fetch_portable_runtime(work)
    jdk = fetch(pins[key+'_JDK_URL'], pins[key+'_JDK_SHA256'], 256 * 1024**2, vendor)
    metadata_file = fetch(pins[key+'_JDK_METADATA_URL'], pins[key+'_JDK_METADATA_SHA256'], 1024**2, vendor)
    metadata = read_json(metadata_file)
    require(metadata.get('os') == 'mac' and metadata.get('arch') == 'aarch64'
            and metadata.get('binary_type') == 'jdk', 'Reference JDK platform differs')
    archives.VENDOR['verify_vendor_build_metadata'](metadata, pins, pins[key+'_JDK_SHA256'])
    # This is the exact hash-checked upstream JDK, with vendor bundle metadata and symlinks.
    jdk_root = work / 'reference-jdk'
    jdk_root.mkdir()
    subprocess.run(['/usr/bin/tar', '-xf', jdk, '-C', jdk_root], check=True, timeout=120)
    home = jdk_root / ('jdk-'+pins['TEMURIN_VERSION']) / 'Contents/Home'
    require((home/'bin/java').is_file(), 'Expected pinned reference JDK layout')
    return vendor, home


def qualify_lifecycle(products, receipt_sha, work, evidence):
    previous = work / 'published-macos'
    previous.mkdir()
    base = f'https://github.com/resoltico/GridGrind/releases/download/v{lifecycle.PREVIOUS_VERSION}'
    for name, (size, expected) in lifecycle.PREVIOUS_ASSETS.items():
        fetch(f'{base}/{name}', expected, size, previous)
    lifecycle.qualify(products, receipt_sha, previous, evidence / 'lifecycle')


def bind(delivery, stage, products, proof, service):
    version = stage['identity']['version']
    assets = delivery/'assets'
    evidence = delivery/'evidence'
    platform_receipt = read_json(products/'portable-candidate.json')
    reference, installed, extracted = (read_json(proof/(name+'.json'))
                                       for name in ('full-jdk','installed','extracted'))
    require(len(reference) == 17 and reference == installed == extracted, 'Portable comparison evidence differs')
    controls = (proof/'installer-controls.log').read_text()
    count = re.search(r'Ran ([1-9][0-9]*) tests', controls)
    require(count and re.search(r'\nOK\s*\Z', controls) and 'test_journal_recovery_at_removal_boundaries' in controls,
            'Missing passing native installer controls')
    platform_identity = read_json(proof/'identity.json')
    require(platform_identity['candidate'] == platform_receipt
            and re.search(r'^ProductVersion:\s*15\.', platform_identity['os'], re.M),
            'Portable evidence must qualify the exact assets on the macOS 15 baseline')
    require(b'requires native access' in (proof/'native-denial.stdout').read_bytes(), 'Missing native denial witness')
    require((proof / 'lifecycle/lifecycle.json').is_file(), 'Missing exact installer lifecycle evidence')
    lifecycle.verify_evidence(read_json(proof / 'lifecycle/lifecycle.json'), platform_receipt['package'],
                              sha_file(products / 'portable-candidate.json')[7:])
    for name in portable_asset_names(version):
        require(not (assets/name).exists(), 'Linux stage already contains portable assets')
        shutil.copyfile(products/name, assets/name)
    shutil.copyfile(products/'portable-candidate.json', delivery/PORTABLE_RECEIPT)
    portable_evidence = evidence/'portable-macos'
    shutil.copytree(proof, portable_evidence)
    write_json(portable_evidence/'linux-stage-service.json', service)
    (assets/'SHA256SUMS').write_text(''.join(sha_file(p)[7:]+'  '+p.name+'\n'
                                           for p in sorted(assets.iterdir()) if p.name != 'SHA256SUMS'))
    (delivery/(LINUX_STAGE+'.json')).unlink()
    stage['role'] = 'delivery'
    stage['checks']['suites'].append({'id':PORTABLE_SUITE, 'status':'PASS', 'tests':len(reference)+7+int(count[1]),
                                    'failures':0, 'errors':0, 'skipped':0,
                                    'evidence':[PORTABLE_RECEIPT, 'evidence/portable-macos/identity.json',
                                                'evidence/portable-macos/installed.json', 'evidence/portable-macos/installer-controls.log',
                                                'evidence/portable-macos/linux-stage-service.json',
                                                'evidence/portable-macos/lifecycle/lifecycle.json']})
    stage['checks']['negativeControls'].append('evidence/portable-macos/native-denial.stdout')
    stage['inventory'] = inventory(delivery)
    stage['inventorySha256'] = sha_bytes(canonical(stage['inventory']))
    write_json(delivery/'candidate.json', stage)
    candidate(delivery)


def require_macos_baseline():
    require(platform.system() == 'Darwin' and platform.machine() == 'arm64'
            and platform.mac_ver()[0].split('.')[0] == '15', 'Expected Apple Silicon macOS 15 runner')
    require(subprocess.check_output(['/usr/sbin/spctl', '--status'], text=True).strip() == 'assessments enabled',
            'Expected standard enabled macOS assessments for download qualification')


def verify_download(delivery, work):
    require_macos_baseline()
    manifest = candidate(delivery)
    work.mkdir()
    products = work/'portable'
    products.mkdir()
    version = manifest['identity']['version']
    for name in portable_asset_names(version):
        shutil.copyfile(delivery/'assets'/name, products/name)
    shutil.copyfile(delivery/PORTABLE_RECEIPT, products/'portable-candidate.json')
    vendor, jdk = fetch_runtimes(work)
    receipt_sha = sha_file(products/'portable-candidate.json')[7:]
    subprocess.run([sys.executable, '-B', 'scripts/portable_macos.py', 'verify', '--version', version,
                    '--jar', delivery/'assets/gridgrind.jar', '--jar-sha256', sha_file(delivery/'assets/gridgrind.jar')[7:],
                    '--vendor-dir', vendor, '--output', products, '--receipt-sha256', receipt_sha], check=True, timeout=300)
    subprocess.run([sys.executable, '-B', 'scripts/qualify_portable_macos.py', '--candidate', products,
                    '--receipt-sha256', receipt_sha, '--jdk-home', jdk, '--evidence', work/'qualification'],
                   check=True, timeout=900)
    qualify_lifecycle(products, receipt_sha, work, work / 'qualification')
    print('Exact downloaded delivery passed command-line installation with macOS assessments enabled.')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--downloaded-delivery', type=Path)
    parser.add_argument('--version')
    parser.add_argument('--source')
    parser.add_argument('--linux-id', type=int)
    parser.add_argument('--linux-digest')
    parser.add_argument('--work', type=Path, required=True)
    args = parser.parse_args()
    if args.downloaded_delivery is not None:
        require(not any((args.version, args.source, args.linux_id, args.linux_digest)), 'Choose exactly one release operation')
        return verify_download(args.downloaded_delivery, args.work)
    require(all((args.version, args.source, args.linux_id, args.linux_digest)), 'Missing trusted Linux stage inputs')
    require_macos_baseline()
    ident = begin(args.version, args.source)
    args.work.mkdir()
    delivery = args.work/'delivery'
    api = Github(ident['repository'], os.environ['GH_TOKEN'])
    transport_sha = 'sha256:'+args.linux_digest.removeprefix('sha256:')
    service = download_role(api, ident, args.linux_id, transport_sha, LINUX_STAGE, delivery)
    delivery.with_suffix('.zip').unlink()
    stage = load_delivery(delivery, LINUX_STAGE)
    require(stage['identity'] == ident and stage['inputHashes'] == working_input_hashes(args.source, source_projection(args.source)),
            'Linux stage differs from the trusted macOS checkout')
    vendor, jdk = fetch_runtimes(args.work)
    products = args.work/'portable'
    jar = delivery/'assets/gridgrind.jar'
    command = [sys.executable, '-B', 'scripts/portable_macos.py']
    inputs = ['--version', args.version, '--jar', str(jar), '--jar-sha256', sha_file(jar)[7:],
              '--vendor-dir', str(vendor), '--output', str(products)]
    subprocess.run([*command, 'build', *inputs], check=True, timeout=300)
    receipt_sha = sha_file(products/'portable-candidate.json')[7:]
    subprocess.run([*command, 'verify', *inputs, '--receipt-sha256', receipt_sha], check=True, timeout=300)
    proof = args.work/'qualification'
    subprocess.run([sys.executable, '-B', 'scripts/qualify_portable_macos.py', '--candidate', products,
                    '--receipt-sha256', receipt_sha, '--jdk-home', jdk, '--evidence', proof], check=True, timeout=900)
    qualify_lifecycle(products, receipt_sha, args.work, proof)
    with (proof/'installer-controls.log').open('wb') as log:
        subprocess.run([sys.executable, '-B', '-m', 'unittest', 'discover', '-s', 'scripts/tests',
                        '-p', 'test_portable_macos.py', '-v'], stdout=log, stderr=subprocess.STDOUT,
                       check=True, timeout=300)
    (proof/'acquisition.txt').write_text('assessments enabled\n'
                                        'GitHub Actions HTTPS download, exact service ZIP digest verified.\n'
                                        'Fresh macOS runner. The saved installer was tested with 0644 permissions.\n'
                                        'Browser quarantine is outside this qualified acquisition route.\n')
    require(not git('status', '--porcelain', '--untracked-files=all').strip(), 'Portable qualification changed source inputs')
    bind(delivery, stage, products, proof, service)


if __name__ == '__main__':
    main()
