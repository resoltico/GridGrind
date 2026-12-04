#!/usr/bin/env python3
"""Replay strict and conflicting options with the pinned JDK and a retained JAR."""

import argparse
import json
from pathlib import Path
import subprocess
import sys
import tempfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from portable_archive import PINS_FILE, VENDOR
from portable_workbook_evidence import verify_vm, workbook_vm_options
from release_candidate import digest, require, sha_file, write_json

OVERRIDES = ['--illegal-native-access=allow', '--illegal-final-field-mutation=allow']
PROBE = '''import java.lang.foreign.*;

public class StrictJvmProbe {
    static final class Sample {
        final String value;
        Sample(String value) { this.value = value; }
    }

    public static void main(String[] args) throws Throwable {
        if (args[0].equals("native")) {
            var linker = Linker.nativeLinker();
            var symbol = linker.defaultLookup().find("getpid").orElseThrow();
            int pid = (int) linker.downcallHandle(symbol, FunctionDescriptor.of(ValueLayout.JAVA_INT)).invokeExact();
            if (pid <= 0) throw new IllegalStateException("Missing process ID");
        } else {
            var sample = new Sample("before");
            var field = Sample.class.getDeclaredField("value");
            field.setAccessible(true);
            field.set(sample, "after");
            if (!field.get(sample).equals("after")) throw new IllegalStateException("Missing field mutation");
        }
        System.out.println("allowed");
    }
}
'''


def verify(jdk, jar, jar_sha, output):
    pins = VENDOR['runtime_pins'](PINS_FILE)
    release = VENDOR['release_properties']((jdk / 'release').read_text())
    require(release['JAVA_RUNTIME_VERSION'] == pins['TEMURIN_VERSION']
            and release['IMPLEMENTOR'] == 'Eclipse Adoptium', 'Use the pinned Temurin JDK')
    require(sha_file(jar) == digest(jar_sha), 'Expected the trusted retained JAR')
    output.mkdir(mode=0o700)
    java = jdk / 'bin/java'
    observations = {}
    with tempfile.TemporaryDirectory(prefix='gridgrind-denial-') as scratch:
        cwd = Path(scratch) / 'direct'
        cwd.mkdir(mode=0o700)
        env = {'HOME': scratch, 'PATH': '/usr/bin:/bin', 'LC_ALL': 'C'}
        source = output / 'StrictJvmProbe.java'
        source.write_text(PROBE, encoding='ascii')
        subprocess.run([jdk / 'bin/javac', '-d', cwd, source], check=True, env=env, timeout=30)
        options = workbook_vm_options(str(cwd), 'startup')
        trace = cwd / 'startup.vm.log'
        overrides = {'strict': [], 'late-allow': OVERRIDES}
        for mode, extra in overrides.items():
            proc = subprocess.run([java, *options[:-1], *extra, options[-1], '-jar', jar,
                                   'version', '--format', 'structured'],
                                  cwd=cwd, env=env, capture_output=True, timeout=30, check=True)
            version = json.loads(proc.stdout)
            mode_trace = output / f'{mode}.vm.log'
            mode_trace.write_bytes(trace.read_bytes())
            (output / f'{mode}.stdout').write_bytes(proc.stdout)
            (output / f'{mode}.stderr').write_bytes(proc.stderr)
            if extra:
                try:
                    verify_vm(mode_trace, str(jar), 'startup', str(cwd))
                except ValueError as error:
                    require(str(error) == 'JVM options differ from the strict workbook runner', str(error))
                else:
                    raise ValueError('The late override trace was accepted')
            else:
                verify_vm(mode_trace, str(jar), 'startup', str(cwd))
            observations[mode] = {'version': version['version'], 'traceSha256': sha_file(mode_trace)}
            for feature, denied in [('native', b'java.lang.IllegalCallerException'),
                                    ('field', b'java.lang.IllegalAccessException')]:
                proc = subprocess.run([java, *options[:-1], *extra, '-cp', cwd, 'StrictJvmProbe', feature],
                                      cwd=cwd, env=env, capture_output=True, timeout=30)
                witness = f'{mode}-{feature}'
                (output / f'{witness}.stdout').write_bytes(proc.stdout)
                (output / f'{witness}.stderr').write_bytes(proc.stderr)
                if extra:
                    require(proc.returncode == 0 and proc.stdout == b'allowed\n', f'Positive control failed: {witness}')
                else:
                    require(proc.returncode != 0 and not proc.stdout and denied in proc.stderr,
                            f'Independent denial control failed: {witness}')
                observations[mode][feature] = {'exitCode': proc.returncode}
    write_json(output / 'controls.json', {'jarSha256': jar_sha, 'runtime': release['JAVA_RUNTIME_VERSION'],
                                         'controls': observations})


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--jdk', required=True, type=Path)
    parser.add_argument('--jar', required=True, type=Path)
    parser.add_argument('--jar-sha256', required=True)
    parser.add_argument('--output', required=True, type=Path)
    args = parser.parse_args()
    verify(args.jdk.resolve(), args.jar.resolve(), args.jar_sha256, args.output.resolve())


if __name__ == '__main__':
    main()
