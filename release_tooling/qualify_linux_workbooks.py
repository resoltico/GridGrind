#!/usr/bin/env python3
"""Run the retained-JAR workbook comparison in an isolated native Linux Docker VM."""

import argparse
import shutil
import subprocess
import tempfile
from pathlib import Path, PurePosixPath

from release_tooling.native_acceptance import (
    STRICT_CONTROLS,
    STRICT_FOLDER,
    STRICT_FORMAT_VERSION,
    STRICT_GUEST_DIR,
    STRICT_REPORT,
    strict_probe_args,
    verify_linux_jvm_denials,
)
from release_tooling.portable_archive import ROOT, VERSION
from release_tooling.portable_targets import TARGETS, asset_names
from release_tooling.portable_workbook_evidence import (
    COMPARISON,
    COMPARISON_VERSION,
    EVIDENCE_FOLDER,
    OCCUPIED_MARKER,
    OCCUPIED_RESPONSE,
    OCCUPIED_WORKSPACE,
    OUTPUT_LIMIT,
    PROVIDER_CLASSES,
    PROVIDER_MAIN,
    RECIPE_FILES,
    RECIPE_WORKSPACE,
    ROUTES,
    STRICT_PROBE,
    WORKLOADS,
    binding,
    security_inputs,
    strict_jvm_options,
    trial_directory,
    verify_jvm_denial,
    verify_workbooks,
    workbook_vm_options,
    workbooks,
)
from release_tooling.release_candidate import COMMIT, digest, identity, read_json, require, sha_file, write_json
from release_tooling.release_targets import RECEIPT, reference, verify_asset, verify_host

PLATFORMS = {"linux-arm64": ("linux/arm64", "aarch64"), "linux-x64": ("linux/amd64", "x86_64")}


def docker(*args, check=True):
    return subprocess.run(["docker", *args], check=check, capture_output=True, timeout=120)


def text(*args):
    return docker(*args).stdout.decode().strip()


def observe_java(guest, cwd, case, argv):
    # The installed launcher execs Java, so the child PID can be bound both to
    # the kernel's executable link and to the PID in the VM's own trace.
    witness = case + ".process"
    observe = """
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
"""
    result = guest("/bin/sh", "-eu", "-c", observe, "workbook-control", cwd, witness, *argv, check=False)
    runtime = guest("/bin/cat", cwd + "/" + witness).stdout.decode().splitlines()
    require(len(runtime) == 3, "Expected one running Java executable witness")
    pid, executable, sha = runtime
    return result, {"pid": int(pid), "executable": executable, "sha256": digest("sha256:" + sha)}


def run_case(guest, cwd, case, command, arguments):
    options = " ".join(["-XshowSettings:properties", *workbook_vm_options(cwd, case, runtime_trace=True)])
    return observe_java(guest, cwd, case, ["env", "JDK_JAVA_OPTIONS=" + options, *command, *arguments])


def strict_controls(guest, copy_out, java, output):
    output.mkdir()
    observations = {}
    for name, (feature, allow) in STRICT_CONTROLS.items():
        options, arguments = strict_probe_args(name)
        command = [
            "/usr/bin/env",
            "-u",
            "JDK_JAVA_OPTIONS",
            "-u",
            "JAVA_TOOL_OPTIONS",
            "-u",
            "_JAVA_OPTIONS",
            java,
            *options,
            *arguments,
        ]
        result, runtime = observe_java(guest, STRICT_GUEST_DIR, name, command)
        stdout, stderr, vm = (output / f"{name}.{ext}" for ext in ("stdout", "stderr", "vm.log"))
        stdout.write_bytes(result.stdout)
        stderr.write_bytes(result.stderr)
        copy_out(f"{STRICT_GUEST_DIR}/{name}.vm.log", vm)
        verify_jvm_denial(result, feature, allow=allow)
        observations[name] = {
            "exitCode": result.returncode,
            "runtime": runtime,
            "vmSha256": sha_file(vm),
            "stdoutSha256": sha_file(stdout),
            "stderrSha256": sha_file(stderr),
        }
    return observations


def run(args):
    rehearsal = args.rehearsal_version is not None
    if rehearsal:
        require(
            args.identity is None
            and args.stage is None
            and args.source_commit is not None
            and COMMIT.fullmatch(args.source_commit)
            and VERSION.fullmatch(args.rehearsal_version)
            and args.archive_sha256 is not None
            and args.installer_sha256 is not None,
            "Rehearsal requires a source commit, version and trusted Linux package digests",
        )
        ident = {"sourceCommit": args.source_commit, "version": args.rehearsal_version}
        stage = None
    else:
        require(
            args.identity is not None and args.stage is not None and args.source_commit is None,
            "Release comparison requires exact release identity and stage records",
        )
        ident = identity(read_json(args.identity, 16384))
        stage = reference(read_json(args.stage, 4096))
    version = ident["version"]
    target = args.target
    jar_sha = digest(args.jar_sha256)
    require(sha_file(args.jar) == jar_sha, "Reference JAR differs from the trusted retained bytes")
    archive, helper = asset_names(version, target)
    platform, machine = PLATFORMS[target]
    machine_name = TARGETS[target].machine
    require(
        text("info", "--format", "{{.Architecture}}") == machine, "This runner requires a matching native Docker host"
    )

    args.output.mkdir(mode=0o700)
    folder = args.output / EVIDENCE_FOLDER
    folder.mkdir(parents=True)
    assets = {}
    for role, name, expected in (
        ("archive", archive, args.archive_sha256),
        ("installer", helper, args.installer_sha256),
    ):
        path = args.assets / name
        require(path.is_file() and not path.is_symlink(), f"Missing or indirect package asset: {name}")
        record = {
            "path": name,
            "size": path.stat().st_size,
            "sha256": sha_file(path) if expected is None else digest(expected),
        }
        verify_asset(record, args.assets, name)
        shutil.copyfile(path, args.output / name)
        verify_asset(record, args.output, name)
        assets[role] = record

    with tempfile.TemporaryDirectory(prefix="gridgrind-workbooks-") as scratch:
        fixtures = Path(scratch) / "fixtures"
        workbooks(fixtures)
        security_inputs(fixtures)
        provider = read_json(fixtures / "full.json")
        provider["execution"]["journal"] = {"level": "VERBOSE"}
        write_json(fixtures / "provider.json", provider)
        occupied = fixtures / OCCUPIED_WORKSPACE
        occupied.mkdir()
        (occupied / "caller.marker").write_bytes(OCCUPIED_MARKER)
        image = text("image", "inspect", "--format", "{{.Id}}", args.image)
        require(
            text("image", "inspect", "--format", "{{.Os}}/{{.Architecture}}", image) == platform,
            "The workbook fixture image must match the native target",
        )
        print(f"Using qualification image {image}", flush=True)
        container = text(
            "run",
            "-d",
            "--rm",
            "--pull=never",
            "--platform",
            platform,
            "--network",
            "none",
            "--user",
            "0:0",
            "--entrypoint",
            "/bin/sleep",
            "--mount",
            "type=volume,destination=/native",
            image,
            "1800",
        )
        try:

            def guest(*argv, check=True):
                return docker(
                    "exec",
                    "--user",
                    "65534:65534",
                    "--env",
                    "HOME=/native/home",
                    "--env",
                    "TMPDIR=/native/home",
                    "--env",
                    "LC_ALL=C.UTF-8",
                    container,
                    *argv,
                    check=check,
                )

            def copy_out(remote, path):
                docker("cp", f"{container}:{remote}", path)

            require(text("exec", container, "uname", "-m") == machine, "The guest is not the expected architecture")
            release = text("exec", container, "/bin/sh", "-c", '. /etc/os-release; printf "%s" "$VERSION_ID"')
            filesystem = text("exec", container, "findmnt", "-no", "FSTYPE", "-T", "/native")
            host = {
                "system": text("exec", container, "/bin/sh", "-c", '. /etc/os-release; printf "%s" "$NAME"'),
                "release": release,
                "build": text("exec", container, "uname", "-r"),
                "machine": machine_name,
                "process": machine_name,
                "filesystem": filesystem,
                "native": True,
            }
            verify_host(target, host)
            print(f"Running {target} workbooks on the {filesystem} volume mounted at /native", flush=True)
            docker(
                "exec",
                container,
                "/bin/sh",
                "-eu",
                "-c",
                f"mkdir /native/assets /native/direct /native/installed /native/home {STRICT_GUEST_DIR}; "
                f"chown 65534:65534 /native/home /native/direct /native/installed {STRICT_GUEST_DIR}",
            )
            for record in assets.values():
                name = record["path"]
                docker("cp", args.output / name, f"{container}:/native/assets/{name}")
                guest_sha = text("exec", container, "sha256sum", f"/native/assets/{name}").split()[0]
                require("sha256:" + guest_sha == record["sha256"], f"Staged guest asset differs: {name}")
            docker("exec", container, "chmod", "755", f"/native/assets/{helper}")
            docker("cp", args.jar, f"{container}:/native/assets/reference.jar")
            direct_jar = text("exec", container, "sha256sum", "/native/assets/reference.jar").split()[0]
            require("sha256:" + direct_jar == jar_sha, "Staged guest JAR differs from the trusted retained bytes")
            inputs = []
            for probe in (PROVIDER_MAIN, STRICT_PROBE):
                name = probe + ".java"
                inputs.append("/native/assets/" + name)
                docker("cp", ROOT / "scripts/fixtures" / name, f"{container}:{inputs[-1]}")
            docker(
                "exec",
                container,
                "/opt/java/openjdk/bin/javac",
                "-cp",
                "/native/assets/reference.jar",
                "-d",
                PROVIDER_CLASSES,
                *inputs,
            )
            guest(f"/native/assets/{helper}", "install", "--archive", f"/native/assets/{archive}")
            launcher = "/native/home/.local/bin/gridgrind"
            root = str(PurePosixPath(text("exec", container, "readlink", "-f", launcher)).parents[1])
            generation = version + "-" + assets["archive"]["sha256"][7:]
            require(
                root == f"/native/home/.local/share/gridgrind/generations/{generation}",
                "The installed launcher resolved outside the expected package generation",
            )
            installed_jar = text("exec", container, "sha256sum", root + "/lib/gridgrind.jar").split()[0]
            require("sha256:" + installed_jar == jar_sha, "Installed and direct JAR bytes differ")
            proof = {
                "formatVersion": 2,
                "identity": ident,
                "target": target,
                "stage": stage,
                "jarSha256": jar_sha,
                **assets,
                "host": host,
            }

            reports = {}
            for route in ROUTES:
                cwd = trial_directory(route)
                docker("cp", str(fixtures) + "/.", f"{container}:{cwd}")
                docker("exec", container, "chown", "-R", "65534:65534", cwd)
                signer = "/native/home/signer.p12"
                if route == "direct":
                    guest(
                        root + "/runtime/bin/keytool",
                        "-genkeypair",
                        "-alias",
                        "fixture",
                        "-keyalg",
                        "RSA",
                        "-keysize",
                        "2048",
                        "-storetype",
                        "PKCS12",
                        "-keystore",
                        signer,
                        "-storepass:file",
                        cwd + "/fixture-secrets/qualification-password",
                        "-dname",
                        "CN=GridGrind synthetic fixture",
                        "-validity",
                        "2",
                    )
                guest("/bin/cp", signer, cwd + "/signer.p12")
                jar = root + "/lib/gridgrind.jar" if route == "installed" else "/native/assets/reference.jar"
                command = [launcher] if route == "installed" else [root + "/runtime/bin/java", "-jar", jar]
                cases = {}
                for case, (arguments, _) in WORKLOADS.items():
                    tag = route + "-" + case
                    log = cwd + "/" + case + ".vm.log"
                    execution = (
                        [root + "/runtime/bin/java", "-cp", jar + ":" + PROVIDER_CLASSES, PROVIDER_MAIN, cwd]
                        if case == "provider"
                        else command
                    )
                    observed, runtime = run_case(guest, cwd, case, execution, arguments)
                    require(
                        0 < len(observed.stdout) <= OUTPUT_LIMIT and 0 < len(observed.stderr) <= OUTPUT_LIMIT,
                        f"Missing or oversized process output for {route}/{case}",
                    )
                    stdout = folder / (tag + ".json")
                    stdout.write_bytes(observed.stdout)
                    stderr = folder / (tag + ".stderr")
                    stderr.write_bytes(observed.stderr)
                    vm = folder / (tag + ".vm.log")
                    copy_out(log, vm)
                    cases[case] = {
                        "exitCode": observed.returncode,
                        "stdoutSha256": sha_file(stdout),
                        "vmSha256": sha_file(vm),
                        "stderrSha256": sha_file(stderr),
                        "runtime": runtime,
                    }
                entries = guest("/bin/ls", "-A", cwd + "/owned-temp").stdout.decode().splitlines()
                broken = guest("sha256sum", cwd + "/broken.xlsx").stdout.decode().split()[0]
                workbook = folder / f"{route}-stream.xlsx"
                copy_out(cwd + "/stream.xlsx", workbook)
                for name in ("font.xlsx", "signed-encrypted.xlsx"):
                    copy_out(cwd + "/" + name, folder / f"{route}-{name}")
                for name in RECIPE_FILES:
                    witness = folder / f"{route}-recipe" / name
                    witness.parent.mkdir(parents=True, exist_ok=True)
                    copy_out(cwd + "/" + RECIPE_WORKSPACE + "/" + name, witness)
                copy_out(cwd + "/" + OCCUPIED_WORKSPACE + "/caller.marker", folder / f"{route}-occupied.marker")
                copy_out(cwd + "/" + OCCUPIED_RESPONSE, folder / f"{route}-{OCCUPIED_RESPONSE}")
                recipe_entries = (
                    guest("find", cwd + "/" + RECIPE_WORKSPACE, "-mindepth", "1", "-printf", "%P\n")
                    .stdout.decode()
                    .splitlines()
                )
                occupied_entries = (
                    guest("find", cwd + "/" + OCCUPIED_WORKSPACE, "-mindepth", "1", "-printf", "%P\n")
                    .stdout.decode()
                    .splitlines()
                )
                reports[route] = {
                    "cwd": cwd,
                    "cases": cases,
                    "streamWorkbookSha256": sha_file(workbook),
                    "recipeEntries": sorted(recipe_entries),
                    "occupiedEntries": sorted(occupied_entries),
                    "afterInvalidZip": {"scratchEntries": entries, "inputSha256": "sha256:" + broken},
                }
            write_json(
                args.output / COMPARISON,
                {
                    "formatVersion": COMPARISON_VERSION,
                    "binding": binding(proof),
                    "installation": {"root": root, "jarSha256": jar_sha},
                    "observations": reports,
                },
            )
            _, controls = verify_workbooks(args.output, proof)
            denial = strict_controls(guest, copy_out, root + "/runtime/bin/java", args.output / STRICT_FOLDER)
            if rehearsal:
                summary = {
                    name: {
                        "exitCode": record["exitCode"],
                        "stdoutSha256": record["stdoutSha256"],
                        "stderrSha256": record["stderrSha256"],
                        "options": strict_jvm_options(allow=STRICT_CONTROLS[name][1]),
                    }
                    for name, record in denial.items()
                }
                write_json(
                    args.output / "workbook-rehearsal.json",
                    {
                        "role": "linux-workbook-rehearsal",
                        "binding": binding(proof),
                        "fixtureImage": image,
                        "network": "none",
                        "workloadMount": "/native",
                        "workbookComparisons": controls,
                        "jvmDenialControls": summary,
                    },
                )
            else:
                write_json(
                    args.output / STRICT_REPORT,
                    {"formatVersion": STRICT_FORMAT_VERSION, "binding": binding(proof), "controls": denial},
                )
                verify_linux_jvm_denials(args.output, proof)
                write_json(args.output / RECEIPT, proof)
            print(f"Validated {len(controls)} exact installed and direct workbook outcomes")
        finally:
            docker("stop", container, check=False)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--assets", required=True, type=Path)
    parser.add_argument("--identity", type=Path)
    parser.add_argument("--stage", type=Path)
    parser.add_argument("--rehearsal-version", help="Run the comparison without creating a release qualification role")
    parser.add_argument("--source-commit", help="Exact source commit of the rehearsal JAR")
    parser.add_argument("--archive-sha256")
    parser.add_argument("--installer-sha256")
    parser.add_argument("--jar", required=True, type=Path)
    parser.add_argument("--jar-sha256", required=True)
    parser.add_argument("--target", required=True, choices=PLATFORMS)
    parser.add_argument(
        "--image", required=True, help="Local Ubuntu 26.04 fixture image with fonts and the test compiler"
    )
    parser.add_argument("--output", required=True, type=Path)
    run(parser.parse_args())


if __name__ == "__main__":
    main()
