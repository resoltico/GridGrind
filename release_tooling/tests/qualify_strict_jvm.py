#!/usr/bin/env python3
"""Replay strict and conflicting options with the pinned JDK and a retained JAR."""

import argparse
import json
import shutil
import subprocess
import tempfile
from pathlib import Path

from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.portable_archive import PINS_FILE, ROOT
from release_tooling.portable_workbook_evidence import (
    STRICT_DENIALS,
    STRICT_OVERRIDES,
    STRICT_PROBE,
    verify_jvm_denial,
    verify_vm,
    workbook_vm_options,
)
from release_tooling.release_candidate import digest, require, sha_file, write_json


def verify(jdk, jar, jar_sha, output):
    pins = vendor_sources.runtime_pins(PINS_FILE)
    release = vendor_sources.release_properties((jdk / "release").read_text())
    require(
        release["JAVA_RUNTIME_VERSION"] == pins["TEMURIN_VERSION"] and release["IMPLEMENTOR"] == "Eclipse Adoptium",
        "Use the pinned Temurin JDK",
    )
    require(sha_file(jar) == digest(jar_sha), "Expected the trusted retained JAR")
    output.mkdir(mode=0o700)
    java = jdk / "bin/java"
    observations = {}
    with tempfile.TemporaryDirectory(prefix="gridgrind-denial-") as scratch:
        cwd = Path(scratch) / "direct"
        cwd.mkdir(mode=0o700)
        env = {"HOME": scratch, "PATH": "/usr/bin:/bin", "LC_ALL": "C"}
        source = output / f"{STRICT_PROBE}.java"
        shutil.copyfile(ROOT / "scripts/fixtures" / source.name, source)
        subprocess.run([jdk / "bin/javac", "-d", cwd, source], check=True, env=env, timeout=30)
        options = workbook_vm_options(str(cwd), "startup")
        trace = cwd / "startup.vm.log"
        overrides = {"strict": [], "late-allow": STRICT_OVERRIDES}
        for mode, extra in overrides.items():
            proc = subprocess.run(
                [java, *options[:-1], *extra, options[-1], "-jar", jar, "version", "--format", "structured"],
                cwd=cwd,
                env=env,
                capture_output=True,
                timeout=30,
                check=True,
            )
            version = json.loads(proc.stdout)
            mode_trace = output / f"{mode}.vm.log"
            mode_trace.write_bytes(trace.read_bytes())
            (output / f"{mode}.stdout").write_bytes(proc.stdout)
            (output / f"{mode}.stderr").write_bytes(proc.stderr)
            if extra:
                try:
                    verify_vm(mode_trace, str(jar), "startup", str(cwd))
                except ValueError as error:
                    require(str(error) == "JVM options differ from the strict workbook runner", str(error))
                else:
                    raise ValueError("The late override trace was accepted")
            else:
                verify_vm(mode_trace, str(jar), "startup", str(cwd))
            observations[mode] = {"version": version["version"], "traceSha256": sha_file(mode_trace)}
            for feature in STRICT_DENIALS:
                proc = subprocess.run(
                    [java, *options[:-1], *extra, "-cp", cwd, STRICT_PROBE, feature],
                    cwd=cwd,
                    env=env,
                    capture_output=True,
                    timeout=30,
                )
                witness = f"{mode}-{feature}"
                (output / f"{witness}.stdout").write_bytes(proc.stdout)
                (output / f"{witness}.stderr").write_bytes(proc.stderr)
                verify_jvm_denial(proc, feature, allow=bool(extra))
                observations[mode][feature] = {"exitCode": proc.returncode}
    write_json(
        output / "controls.json",
        {"jarSha256": jar_sha, "runtime": release["JAVA_RUNTIME_VERSION"], "controls": observations},
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--jdk", required=True, type=Path)
    parser.add_argument("--jar", required=True, type=Path)
    parser.add_argument("--jar-sha256", required=True)
    parser.add_argument("--output", required=True, type=Path)
    args = parser.parse_args()
    verify(args.jdk.resolve(), args.jar.resolve(), args.jar_sha256, args.output.resolve())


if __name__ == "__main__":
    main()
