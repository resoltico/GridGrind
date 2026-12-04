#!/usr/bin/env python3
"""Exercise a verified portable candidate against its retained JAR on native Apple Silicon."""

import argparse
import hashlib
import json
from pathlib import Path
import runpy
import shutil
import stat
import subprocess
import tempfile
import uuid
import zipfile

import portable_macos as portable

BENCH = runpy.run_path(str(portable.ROOT / 'scripts/java27-qualification.py'))
FLAGS = BENCH['FLAGS']
GRANT = BENCH['grant']


def write(path, data):
    path.write_bytes(portable.encoded(data))


def workbooks(root):
    BENCH['prepare'](root)
    source = {'type': 'FILE', 'path': 'source.xlsx'}
    grant = GRANT(['GET_WORKBOOK_SUMMARY'], [source])
    invalid = json.loads((root / 'full.json').read_text())
    invalid['source']['path'] = 'broken.xlsx'
    (root / 'broken.xlsx').write_bytes(b'PK\x03\x04truncated-zip')
    write(root / 'broken.json', invalid)
    write(root / 'broken-grant.json', GRANT(['GET_WORKBOOK_SUMMARY'], [{'type': 'FILE', 'path': 'broken.xlsx'}]))
    (root / 'occupied.json').write_text('caller-owned response')
    (root / 'owned-temp').mkdir()
    plan = json.loads((portable.ROOT / 'examples/source-backed-input-request.json').read_text())
    title = next(step for step in plan['steps'] if step['stepId'] == 'set-title-from-file')
    title['action']['value']['value'] = {'type': 'STANDARD_INPUT'}
    write(root / 'stdin-conflict.json', plan)
    write(root / 'font-grant.json', GRANT(['ENSURE_SHEET', 'SET_SIGNATURE_LINE', 'GET_DRAWING_OBJECTS'],
          publication={'type': 'SAVE_AS', 'path': 'font.xlsx', 'ifExists': 'REJECT'}))
    font = json.loads((portable.ROOT / 'cli/src/test/resources/container/signature.json').read_text())
    font['persistence'] = {'type': 'SAVE_AS', 'path': 'font.xlsx', 'ifExists': 'REJECT'}
    font['execution']['journal']['level'] = 'SUMMARY'
    write(root / 'font.json', font)
    write(root / 'full-grant.json', grant)


def security_inputs(root):
    secret = {'id': 'qualification-password'}
    key_dir = root / 'fixture-secrets'
    key_dir.mkdir()
    key = key_dir / secret['id']
    key.write_text('GridGrind synthetic qualification only')
    key.chmod(0o600)
    source = {'type': 'EXISTING', 'path': 'signed-encrypted.xlsx', 'security': {'passwordRef': secret}}
    publication = {'type': 'SAVE_AS', 'path': source['path'], 'ifExists': 'REJECT'}
    write_plan = {'protocolVersion': 1, 'source': {'type': 'NEW'}, 'persistence': {**publication, 'security': {
        'encryption': {'type': 'ENCRYPT', 'encryption': {'passwordRef': secret}},
        'signature': {'type': 'SIGN', 'signature': {'pkcs12Path': 'signer.p12', 'keystorePasswordRef': secret}}}},
        'steps': [{'stepId': 'sheet', 'target': {'type': 'SHEET_BY_NAME', 'name': 'Verified'},
                   'action': {'type': 'ENSURE_SHEET'}}]}
    read_plan = {'protocolVersion': 1, 'source': source, 'persistence': {'type': 'NONE'},
                 'steps': [{'stepId': 'security', 'target': {'type': 'WORKBOOK_CURRENT'},
                            'query': {'type': 'GET_PACKAGE_SECURITY'}}]}
    write(root / 'encrypt.json', write_plan)
    write(root / 'decrypt.json', read_plan)
    for name, grant in [('encrypt', GRANT(['ENSURE_SHEET'], [{'type': 'FILE', 'path': 'signer.p12'}], publication)),
                        ('decrypt', GRANT(['GET_PACKAGE_SECURITY'], [{'type': 'FILE', 'path': source['path']}]))]:
        grant['allowedSecretReferences'] = [secret]
        write(root / f'{name}-grant.json', grant)
    return key


def result(output, run_root):
    return BENCH['portable_evidence'](json.loads(output), str(run_root))


def workbook_parts(path, generated_setup_id=None):
    with zipfile.ZipFile(path) as workbook:
        parts = {}
        for name in sorted(workbook.namelist()):
            contents = workbook.read(name)
            if generated_setup_id and name == 'xl/drawings/vmlDrawing0.vml':
                identifier = generated_setup_id.encode('ascii')
                portable.require(contents.count(identifier) == 1, 'Generated signature ID differs from the VML witness')
                contents = contents.replace(identifier, b'<generated-setup-id>')
            parts[name] = hashlib.sha256(contents).hexdigest()
    return parts


def qualification(label, command, runtime, root, evidence, *, launcher):
    home = root / 'empty home'
    home.mkdir()
    env = {'HOME': str(home), 'PATH': '/nonexistent', 'JAVA_HOME': '/broken-host-java', 'LC_ALL': 'en_US.UTF-8'}
    traces = evidence / label
    traces.mkdir()

    def run(name, args, stdin=None, status=0, options=''):
        vm_log = traces / f'{name}.vm.log'
        flags = [*FLAGS, f'-Xlog:arguments=info:file={vm_log}', '-Duser.language=lv', '-Duser.country=LV']
        run_env = {**env, 'JDK_JAVA_OPTIONS': ' '.join(f'"{flag}"' for flag in flags) + ' ' + options}
        process = subprocess.run([*command, *args], cwd=root, env=run_env, input=stdin,
                                 stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=90)
        (traces / f'{name}.stdout').write_bytes(process.stdout)
        (traces / f'{name}.stderr').write_bytes(process.stderr)
        portable.require((process.returncode == status if status is not None else process.returncode != 0),
                         f'{label} {name} unexpected exit {process.returncode}')
        if not options.startswith('--gridgrind-invalid'):
            trace = vm_log.read_text()
            portable.require(all(flag in trace for flag in FLAGS[-2:]) and 'jvm_args:' in trace,
                             f'{label} {name} did not apply both JVM denial flags')
        return process

    evidence_rows = {}
    for name, (args, backend) in BENCH['WORKLOADS'].items():
        process = run(name, args, options='-XshowSettings:properties' if name == 'startup' else '')
        decoded = result(process.stdout, root)
        if backend:
            portable.require(decoded['status'] == 'SUCCEEDED'
                             and decoded['evidence']['admission']['executionStrategy']['backend'] == backend,
                             f'{label} {name} did not use {backend}')
        elif name == 'static':
            portable.require(decoded['valid'], f'{label} static doctor was invalid')
        else:
            settings = process.stderr.decode()
            portable.require(f'java.home = {runtime}' in settings and 'os.arch = aarch64' in settings
                             and 'user.language = lv' in settings and 'user.country = LV' in settings,
                             f'{label} private Java identity or locale was not applied')
        evidence_rows[name] = decoded
    evidence_rows['stream-workbook'] = workbook_parts(root / 'stream.xlsx')
    portable.require(len(evidence_rows['stream-workbook']) > 4, 'Streaming workbook parts are missing')
    with zipfile.ZipFile(root / 'stream.xlsx') as workbook:
        portable.require(workbook.read('xl/worksheets/sheet1.xml').count(b'<row ') == 1203, 'Unexpected streaming row count')
    bound = run('bound', ['doctor', '--request', 'full.json', '--grant', 'full-grant.json'])
    evidence_rows['bound'] = result(bound.stdout, root)
    portable.require(evidence_rows['bound']['valid'], f'{label} bound doctor was invalid')
    relative = 'workflow µ [$;()]'
    recipe = ['recipe', 'materialize', 'CUSTOM_XML', '--workspace', relative]
    published = run('native-recipe', recipe)
    portable.require((root / relative).is_dir(), 'Native recipe did not publish to the relative destination')
    evidence_rows['native-recipe'] = result(published.stdout, root)
    files = {path.relative_to(root / relative).as_posix(): portable.digest(path)
             for path in (root / relative).rglob('*') if path.is_file()}
    occupied = run('recipe-occupied', recipe, status=2)
    collision = result(occupied.stdout, root)
    problem = collision['problems'][0]
    portable.require(problem['message'] == f'Workspace already exists: {root / relative}', 'Wrong recipe collision reason')
    problem['message'] = problem['message'].replace(str(root), '<trial>', 1)
    evidence_rows['recipe-occupied'] = collision
    portable.require(files == {path.relative_to(root / relative).as_posix(): portable.digest(path)
                              for path in (root / relative).rglob('*') if path.is_file()}, 'Recipe collision changed files')
    evidence_rows['recipe-files'] = files
    request = ['run', '--request', '-', '--execution-root', '.', '--grant', 'full-grant.json']
    stdin = run('stdin', request, stdin=(root / 'full.json').read_bytes())
    portable.require(result(stdin.stdout, root)['status'] == 'SUCCEEDED', 'Stdin plan failed')
    evidence_rows['stdin'] = result(stdin.stdout, root)
    conflict = run('stdin-conflict', request, stdin=(root / 'stdin-conflict.json').read_bytes(), status=2)
    portable.require(b'STANDARD_INPUT' in conflict.stdout, 'Stdin authority conflict was not the expected refusal')
    evidence_rows['stdin-conflict'] = result(conflict.stdout, root)
    full = BENCH['WORKLOADS']['full'][0]
    response = run('occupied-response', [*full, '--response', 'occupied.json'], status=1)
    diagnostics = [line for line in response.stderr.splitlines() if not line.startswith(b'NOTE: Picked up JDK_JAVA_OPTIONS:')]
    evidence_rows['occupied-response'] = result(b'\n'.join(diagnostics), root)
    portable.require((root / 'occupied.json').read_text() == 'caller-owned response' and not response.stdout
                     and evidence_rows['occupied-response']['reason'] == 'RESPONSE_PATH_EXISTS',
                     'Occupied response did not preserve the caller-owned file and refusal contract')
    broken = run('invalid-zip', ['run', '--request', 'broken.json', '--grant', 'broken-grant.json',
                                '--temp-root', 'owned-temp'], status=1)
    portable.require(not list((root / 'owned-temp').iterdir()) and (root / 'broken.xlsx').read_bytes() == b'PK\x03\x04truncated-zip',
                     'Invalid ZIP did not leave the requested scratch parent and source intact')
    evidence_rows['invalid-zip'] = result(broken.stdout, root)
    font = run('font', ['run', '--request', 'font.json', '--grant', 'font-grant.json'])
    portable.require(b'BudgetSignature' in font.stdout and result(font.stdout, root)['status'] == 'SUCCEEDED',
                     'Font-backed signature plan failed')
    font_output = result(font.stdout, root)
    font_workbook = root / 'font.xlsx'
    publication = font_output['persistence']['publication']
    portable.require(publication['sha256'] == portable.digest(font_workbook)
                     and publication['byteSize'] == font_workbook.stat().st_size, 'Font workbook publication witness differs')
    setup = font_output['inspections'][0]['drawingObjects'][0]['setup']
    setup_id = setup['setupId']
    portable.require(uuid.UUID(setup_id).version == 4, 'Font workbook is missing a generated signature setup ID')
    setup['setupId'] = '<generated-setup-id>'
    publication['sha256'] = '<verified-raw-sha256>'
    publication['byteSize'] = '<verified-raw-size>'
    evidence_rows['font'] = font_output
    evidence_rows['font-workbook'] = workbook_parts(font_workbook, setup_id)
    key = security_inputs(root)
    process = subprocess.run([runtime / 'bin/keytool', '-genkeypair', '-alias', 'fixture', '-keyalg', 'RSA',
                              '-keysize', '2048', '-storetype', 'PKCS12', '-keystore', 'signer.p12',
                              '-storepass:file', key, '-dname', 'CN=GridGrind synthetic fixture', '-validity', '2'],
                             env=env, cwd=root, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=30)
    (traces / 'keytool.stderr').write_bytes(process.stderr)
    process.check_returncode()
    for action in ('encrypt', 'decrypt'):
        process = run(action, ['run', '--request', action + '.json', '--grant', action + '-grant.json',
                               '--secrets-provider', 'fixture-secrets'])
        payload = result(process.stdout, root)
        portable.require(payload['status'] == 'SUCCEEDED', f'{label} {action} failed')
    security = payload['inspections'][0]['security']
    portable.require(security['encryption']['type'] == 'ENCRYPTED' and len(security['signatures']) == 1
                     and security['signatures'][0]['state'] == 'VALID', 'Encrypted workbook signature failed revalidation')
    evidence_rows['security'] = {'encryption': security['encryption']['type'], 'signature': security['signatures'][0]['state']}
    if launcher:
        rejected = run('jvm-override', ['version', '--format', 'structured'], status=1, options='--gridgrind-invalid')
        portable.require(not rejected.stdout and b'Unrecognized option' in rejected.stderr, 'JVM options override did not reach Java')
    return evidence_rows


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--candidate', type=Path, required=True)
    parser.add_argument('--receipt-sha256', required=True, help='Trusted candidate receipt SHA-256')
    parser.add_argument('--jdk-home', type=Path, required=True)
    parser.add_argument('--evidence', type=Path, required=True)
    args = parser.parse_args()
    os_identity = subprocess.check_output(['/usr/bin/sw_vers'], text=True).strip()
    candidate = args.candidate.resolve()
    jdk = args.jdk_home.resolve()
    evidence = args.evidence.resolve()
    evidence.mkdir()
    receipt_file = candidate / portable.RECEIPT
    portable.check_file(receipt_file, args.receipt_sha256)
    portable.require(receipt_file.stat().st_size <= 16 * 1024, 'Invalid candidate receipt size')
    receipt = json.loads(receipt_file.read_bytes())
    version = receipt['package']['version']
    portable.require(portable.VERSION.fullmatch(version) and len(version) <= 64
                     and receipt['archive'] == f'gridgrind-{version}-macos-arm64.tar.gz'
                     and receipt['installer'] == portable.INSTALLER, 'Invalid portable candidate identity')
    archive = candidate / receipt['archive']
    installer = candidate / portable.INSTALLER
    portable.check_file(archive, receipt['package']['archiveSha256'])
    portable.check_file(installer, receipt['installerSha256'])
    identity = portable.VENDOR['release_properties']((jdk / 'release').read_text())
    portable.require(identity['JAVA_RUNTIME_VERSION'] == receipt['runtime']['version'] and identity['IMAGE_TYPE'] == 'JDK'
                     and identity['BUILD_SOURCE'] == 'git:' + receipt['runtime']['buildCommit']
                     and receipt['runtime']['sourceCommit'].startswith(identity['SOURCE'].rsplit(':', 1)[-1]),
                     'Full reference JDK differs from the bundled Java tuple')
    with tempfile.TemporaryDirectory(dir='/private/tmp', prefix='gridgrind-qualify-') as scratch:
        scratch = Path(scratch)
        received = scratch / 'received assets'
        received.mkdir()
        saved = received / installer.name
        saved_archive = received / archive.name
        shutil.copyfile(installer, saved)
        saved.chmod(0o644)
        shutil.copyfile(archive, saved_archive)
        portable.check_file(saved, receipt['installerSha256'])
        portable.check_file(saved_archive, receipt['package']['archiveSha256'])
        saved_mode = stat.S_IMODE(saved.stat().st_mode)
        portable.require(saved_mode == 0o644, 'Expected a detached saved script with ordinary file permissions')
        transported = portable.extract(saved_archive, scratch, 'gridgrind-' + receipt['package']['version'])
        portable.verify_signature(transported / 'runtime')
        jar = transported / 'lib/gridgrind.jar'
        portable.check_file(jar, receipt['package']['jarSha256'])
        bin_dir = scratch / 'command dir µ [$;()]'
        bin_dir.mkdir()
        environment = {'HOME': str(scratch), 'PATH': '/nonexistent', 'JAVA_HOME': '/broken-host-java'}
        install = subprocess.run(['/bin/sh', saved, '--archive', saved_archive, '--install-dir', bin_dir], env=environment,
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
        (evidence / 'install.log').write_bytes(install.stdout)
        install.check_returncode()
        launcher = bin_dir / 'gridgrind'
        installed = launcher.resolve().parents[1]
        state = bin_dir / '.gridgrind-install'
        before_inventory = portable.inventory(state)
        before_selector = (launcher.lstat().st_ino, launcher.readlink())
        nested = subprocess.run(['/bin/sh', saved, '--archive', saved_archive, '--install-dir', installed / 'lib'],
                                cwd=scratch, env=environment, capture_output=True, timeout=30)
        (evidence / 'nested-install.log').write_bytes(nested.stdout + nested.stderr)
        portable.require(nested.returncode == 1 and b'reserved GridGrind directory' in nested.stderr
                         and portable.inventory(state) == before_inventory
                         and (launcher.lstat().st_ino, launcher.readlink()) == before_selector,
                         'Nested installation refusal changed the outer inventory or selector')
        java_home = installed / 'runtime/Contents/Home'
        portable.verify_signature(installed / 'runtime')
        (evidence / 'codesign.txt').write_bytes(subprocess.check_output(
            ['/usr/bin/codesign', '-dv', '--verbose=4', installed / 'runtime'], stderr=subprocess.STDOUT))
        write(evidence / 'identity.json', {'os': os_identity, 'filesystem': subprocess.check_output(
              ['/bin/df', '-P', scratch], text=True), 'candidate': receipt, 'jdk': identity['JAVA_RUNTIME_VERSION'],
              'savedInstallerMode': f'{saved_mode:04o}', 'installerShell': '/bin/sh'})
        for name in ('full-jdk', 'installed', 'extracted'):
            workbooks(scratch / name)
        reference = qualification('full-jdk', [jdk / 'bin/java', '-jar', jar], jdk, scratch / 'full-jdk', evidence, launcher=False)
        actual = qualification('installed', [launcher], java_home, scratch / 'installed', evidence, launcher=True)
        extracted = qualification('extracted', [transported / 'bin/gridgrind'], transported / 'runtime/Contents/Home',
                                  scratch / 'extracted', evidence, launcher=True)
        for report, observations in (('full-jdk', reference), ('installed', actual), ('extracted', extracted)):
            write(evidence / (report + '.json'), observations)
        for label in reference:
            portable.require(reference[label] == actual[label] == extracted[label], f'JDK and portable evidence differ for {label}')
        direct = subprocess.run([transported / 'bin/gridgrind', 'version', '--format', 'structured'],
                                cwd=scratch / 'installed', env=environment, capture_output=True, timeout=30, check=True)
        portable.require(json.loads(direct.stdout) == actual['startup'] and not direct.stderr, 'Extracted launcher differs')
        denial = subprocess.run([java_home / 'bin/java', *FLAGS, '-cp', jar, 'dev.erst.gridgrind.cli.App',
                                 'recipe', 'materialize', 'CUSTOM_XML', '--workspace', 'denied'], cwd=scratch,
                                env=environment, capture_output=True, timeout=45)
        (evidence / 'native-denial.stdout').write_bytes(denial.stdout)
        (evidence / 'native-denial.stderr').write_bytes(denial.stderr)
        portable.require(denial.returncode == 2 and b'requires native access' in denial.stdout
                         and not (scratch / 'denied').exists(), 'Native recipe denial control did not refuse publication')
        saved_archive.unlink()
        removal = subprocess.run(['/bin/sh', saved, '--uninstall', '--install-dir', bin_dir], cwd=scratch, env=environment,
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=120)
        (evidence / 'removal.log').write_bytes(removal.stdout)
        removal.check_returncode()
        portable.require(not list(bin_dir.iterdir()) and (scratch / 'installed/stream.xlsx').is_file(),
                         'Offline removal changed caller-owned files or left owned state')
        print(f'Passed {len(reference)} exact or run-local-normalized comparisons and the native denial control.')


if __name__ == '__main__':
    main()
