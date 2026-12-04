#!/usr/bin/env python3
"""Run the retained-JAR workbook comparison in an isolated native Linux Docker VM."""

import argparse
from pathlib import Path, PurePosixPath
import shutil
import subprocess
import tempfile

from portable_archive import ROOT
from portable_targets import TARGETS, asset_names
from portable_workbook_evidence import (COMPARISON, EVIDENCE_FOLDER, OCCUPIED_MARKER, OCCUPIED_WORKSPACE,
                                        OUTPUT_LIMIT, PROVIDER_CLASSES, PROVIDER_MAIN, RECIPE_FILES,
                                        RECIPE_WORKSPACE, ROUTES, WORKLOADS, binding, security_inputs,
                                        trial_directory, verify_workbooks, workbook_vm_options, workbooks)
from release_candidate import digest, identity, read_json, require, sha_file, write_json
from release_targets import RECEIPT, reference, verify_host

PLATFORMS = {'linux-arm64': ('linux/arm64', 'aarch64'), 'linux-x64': ('linux/amd64', 'x86_64')}


def docker(*args, check=True):
    return subprocess.run(['docker', *args], check=check, capture_output=True, timeout=120)


def text(*args):
    return docker(*args).stdout.decode().strip()


def row(path):
    return {'path': path.name, 'size': path.stat().st_size, 'sha256': sha_file(path)}


def run_case(guest, cwd, case, command, arguments):
    options = ' '.join(['-XshowSettings:properties', *workbook_vm_options(cwd, case, runtime_trace=True)])
    # The installed launcher execs Java, so the child PID can be bound both to
    # the kernel's executable link and to the PID in the VM's own trace.
    witness = case + '.process'
    observe = '''
cd "$1"
witness=$2
shift 2
"$@" &
pid=$!
while kill -0 "$pid" 2>/dev/null; do
    executable=$(readlink "/proc/$pid/exe") || executable=
    case $executable in
        */bin/java)
            if hash=$(sha256sum "/proc/$pid/exe") && [ "$(readlink "/proc/$pid/exe")" = "$executable" ]; then
                printf '%s\\n%s\\n%s\\n' "$pid" "$executable" "${hash%% *}" > "$witness"
                break
            fi ;;
    esac
    sleep .01
done
wait "$pid"
'''
    result = guest('/bin/sh', '-eu', '-c', observe, 'workbook-control', cwd, witness,
                   'env', 'JDK_JAVA_OPTIONS=' + options, *command, *arguments, check=False)
    runtime = guest('/bin/cat', cwd + '/' + witness).stdout.decode().splitlines()
    require(len(runtime) == 3, 'Expected one running Java executable witness')
    pid, executable, sha = runtime
    return result, {'pid': int(pid), 'executable': executable, 'sha256': digest('sha256:' + sha)}


def run(args):
    ident = identity(read_json(args.identity, 16384))
    stage = reference(read_json(args.stage, 4096))
    version = ident['version']
    target = args.target
    jar_sha = digest(args.jar_sha256)
    require(sha_file(args.jar) == jar_sha, 'Reference JAR differs from the trusted retained bytes')
    archive, helper = asset_names(version, target)
    platform, machine = PLATFORMS[target]
    machine_name = TARGETS[target].machine
    require(text('info', '--format', '{{.Architecture}}') == machine, 'This runner requires a matching native Docker host')

    args.output.mkdir(mode=0o700)
    folder = args.output / EVIDENCE_FOLDER
    folder.mkdir(parents=True)
    for name in (archive, helper):
        shutil.copyfile(args.assets / name, args.output / name)

    with tempfile.TemporaryDirectory(prefix='gridgrind-workbooks-') as scratch:
        fixtures = Path(scratch) / 'fixtures'
        workbooks(fixtures)
        security_inputs(fixtures)
        provider = read_json(fixtures / 'full.json')
        provider['execution']['journal'] = {'level': 'VERBOSE'}
        write_json(fixtures / 'provider.json', provider)
        occupied = fixtures / OCCUPIED_WORKSPACE
        occupied.mkdir()
        (occupied / 'caller.marker').write_bytes(OCCUPIED_MARKER)
        image = text('image', 'inspect', '--format', '{{.Id}}', args.image)
        print(f'Using qualification image {image}', flush=True)
        container = text('run', '-d', '--rm', '--pull=never', '--platform', platform, '--network', 'none',
                         '--user', '0:0', '--entrypoint', '/bin/sleep',
                         '--mount', 'type=volume,destination=/native', image, '1800')
        try:
            def guest(*argv, check=True):
                return docker('exec', '--user', '65534:65534', '--env', 'HOME=/native/home',
                              '--env', 'TMPDIR=/native/home', '--env', 'LC_ALL=C.UTF-8', container, *argv, check=check)

            def copy_out(remote, path):
                docker('cp', f'{container}:{remote}', path)

            docker('exec', container, '/bin/sh', '-eu', '-c',
                   'mkdir /native/assets /native/direct /native/installed /native/home; '
                   'chown 65534:65534 /native/home /native/direct /native/installed')
            for name in (archive, helper):
                docker('cp', args.output / name, f'{container}:/native/assets/{name}')
            docker('exec', container, 'chmod', '755', f'/native/assets/{helper}')
            docker('cp', args.jar, f'{container}:/native/assets/reference.jar')
            docker('cp', ROOT / 'scripts/fixtures/GridGrindProviderProbe.java',
                   f'{container}:/native/assets/{PROVIDER_MAIN}.java')
            docker('exec', container, '/opt/java/openjdk/bin/javac', '-cp', '/native/assets/reference.jar',
                   '-d', PROVIDER_CLASSES, f'/native/assets/{PROVIDER_MAIN}.java')
            require(text('exec', container, 'uname', '-m') == machine, 'The guest is not the expected architecture')
            release = text('exec', container, '/bin/sh', '-c', '. /etc/os-release; printf "%s" "$VERSION_ID"')
            filesystem = text('exec', container, 'findmnt', '-no', 'FSTYPE', '-T', '/native')
            host = {'system': text('exec', container, '/bin/sh', '-c', '. /etc/os-release; printf "%s" "$NAME"'),
                    'release': release, 'build': text('exec', container, 'uname', '-r'),
                    'machine': machine_name, 'process': machine_name, 'filesystem': filesystem, 'native': True}
            verify_host(target, host)
            guest(f'/native/assets/{helper}', '--archive', f'/native/assets/{archive}')
            launcher = '/native/home/.local/bin/gridgrind'
            root = str(PurePosixPath(text('exec', container, 'readlink', '-f', launcher)).parents[1])
            installed_jar = text('exec', container, 'sha256sum', root + '/lib/gridgrind.jar').split()[0]
            direct_jar = text('exec', container, 'sha256sum', '/native/assets/reference.jar').split()[0]
            require('sha256:' + installed_jar == 'sha256:' + direct_jar == jar_sha,
                    'Installed and direct JAR bytes differ')
            proof = {'formatVersion': 2, 'identity': ident, 'target': target, 'stage': stage, 'jarSha256': jar_sha,
                     'archive': row(args.output / archive), 'installer': row(args.output / helper), 'host': host}

            reports = {}
            for route in ROUTES:
                cwd = trial_directory(route)
                docker('cp', str(fixtures) + '/.', f'{container}:{cwd}')
                docker('exec', container, 'chown', '-R', '65534:65534', cwd)
                signer = '/native/home/signer.p12'
                if route == 'direct':
                    guest(root + '/runtime/bin/keytool', '-genkeypair', '-alias', 'fixture', '-keyalg', 'RSA',
                          '-keysize', '2048', '-storetype', 'PKCS12', '-keystore', signer, '-storepass:file',
                          cwd + '/fixture-secrets/qualification-password', '-dname', 'CN=GridGrind synthetic fixture',
                          '-validity', '2')
                guest('/bin/cp', signer, cwd + '/signer.p12')
                jar = root + '/lib/gridgrind.jar' if route == 'installed' else '/native/assets/reference.jar'
                command = [launcher] if route == 'installed' else [root + '/runtime/bin/java', '-jar',
                                                                  jar]
                cases = {}
                for case, (arguments, _) in WORKLOADS.items():
                    tag = route + '-' + case
                    log = cwd + '/' + case + '.vm.log'
                    execution = ([root + '/runtime/bin/java', '-cp', jar + ':' + PROVIDER_CLASSES, PROVIDER_MAIN, cwd]
                                 if case == 'provider' else command)
                    observed, runtime = run_case(guest, cwd, case, execution, arguments)
                    require(0 < len(observed.stdout) <= OUTPUT_LIMIT and 0 < len(observed.stderr) <= OUTPUT_LIMIT,
                            f'Missing or oversized process output for {route}/{case}')
                    stdout = folder / (tag + '.json')
                    stdout.write_bytes(observed.stdout)
                    stderr = folder / (tag + '.stderr')
                    stderr.write_bytes(observed.stderr)
                    vm = folder / (tag + '.vm.log')
                    copy_out(log, vm)
                    cases[case] = {'exitCode': observed.returncode, 'stdoutSha256': sha_file(stdout),
                                   'vmSha256': sha_file(vm), 'stderrSha256': sha_file(stderr), 'runtime': runtime}
                entries = guest('/bin/ls', '-A', cwd + '/owned-temp').stdout.decode().splitlines()
                broken = guest('sha256sum', cwd + '/broken.xlsx').stdout.decode().split()[0]
                workbook = folder / f'{route}-stream.xlsx'
                copy_out(cwd + '/stream.xlsx', workbook)
                for name in ('font.xlsx', 'signed-encrypted.xlsx'):
                    copy_out(cwd + '/' + name, folder / f'{route}-{name}')
                for name in RECIPE_FILES:
                    witness = folder / f'{route}-recipe' / name
                    witness.parent.mkdir(parents=True, exist_ok=True)
                    copy_out(cwd + '/' + RECIPE_WORKSPACE + '/' + name, witness)
                copy_out(cwd + '/' + OCCUPIED_WORKSPACE + '/caller.marker', folder / f'{route}-occupied.marker')
                recipe_entries = guest('find', cwd + '/' + RECIPE_WORKSPACE, '-mindepth', '1',
                                       '-printf', '%P\n').stdout.decode().splitlines()
                occupied_entries = guest('find', cwd + '/' + OCCUPIED_WORKSPACE, '-mindepth', '1',
                                         '-printf', '%P\n').stdout.decode().splitlines()
                reports[route] = {'cwd': cwd, 'cases': cases, 'streamWorkbookSha256': sha_file(workbook),
                                  'recipeEntries': sorted(recipe_entries), 'occupiedEntries': sorted(occupied_entries),
                                  'afterInvalidZip': {'scratchEntries': entries, 'inputSha256': 'sha256:' + broken}}
            write_json(args.output / COMPARISON, {'formatVersion': 3, 'binding': binding(proof),
                                                  'installation': {'root': root, 'jarSha256': jar_sha},
                                                  'observations': reports})
            _, controls = verify_workbooks(args.output, proof)
            write_json(args.output / RECEIPT, proof)
            print(f'Validated {len(controls)} exact installed and direct workbook outcomes')
        finally:
            docker('stop', container, check=False)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--assets', required=True, type=Path)
    parser.add_argument('--identity', required=True, type=Path)
    parser.add_argument('--stage', required=True, type=Path)
    parser.add_argument('--jar', required=True, type=Path)
    parser.add_argument('--jar-sha256', required=True)
    parser.add_argument('--target', required=True, choices=PLATFORMS)
    parser.add_argument('--image', required=True, help='Local Ubuntu 26.04 fixture image with fonts and the test compiler')
    parser.add_argument('--output', required=True, type=Path)
    run(parser.parse_args())


if __name__ == '__main__':
    main()
