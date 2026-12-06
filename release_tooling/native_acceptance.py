"""Verify native acceptance observations without crediting a complete suite."""

import re
from pathlib import PurePosixPath
from subprocess import CompletedProcess

from release_tooling.portable_targets import asset_names
from release_tooling.portable_workbook_evidence import (
    COMPARISON,
    OUTPUT_LIMIT,
    PROVIDER_CLASSES,
    STRICT_DENIALS,
    STRICT_PROBE,
    VM_LINE,
    binding,
    bounded_file,
    runtime_executable_sha,
    strict_jvm_options,
    verify_jvm_denial,
)
from release_tooling.release_candidate import canonical, digest, exact, read_json, require, sha_bytes

STRICT_FOLDER = "evidence/jvm-denial"
STRICT_REPORT = f"{STRICT_FOLDER}/observations.json"
STRICT_FORMAT_VERSION = 1
STRICT_GUEST_DIR = "/native/strict-jvm"
STRICT_CONTROLS = {
    f"{mode}-{feature}": (feature, allow)
    for mode, allow in (("strict", False), ("late-allow", True))
    for feature in STRICT_DENIALS
}


def strict_probe_args(control):
    feature, allow = STRICT_CONTROLS[control]
    options = [
        *strict_jvm_options(allow=allow),
        f"-Xlog:arguments=info,os=info:file={STRICT_GUEST_DIR}/{control}.vm.log",
    ]
    return options, ["-cp", PROVIDER_CLASSES, STRICT_PROBE, feature]


def verify_strict_trace(data, control, runtime, runtime_home, java_sha):
    exact(runtime, ("pid", "executable", "sha256"))
    require(
        type(runtime["pid"]) is int
        and runtime["pid"] > 0
        and runtime["executable"] == runtime_home + "/bin/java"
        and runtime["sha256"] == java_sha,
        "Denial probe did not use the packaged Java executable",
    )
    lines = data.split(b"\n")
    records = [VM_LINE.fullmatch(line) for line in lines[:-1]]
    require(lines[-1] == b"" and all(records), "Malformed JVM denial trace")
    options, command = strict_probe_args(control)
    expected = [
        "VM Arguments:",
        "jvm_args: " + " ".join(options) + " ",
        "java_command: " + " ".join(command[2:]),
        f"java_class_path (initial): {PROVIDER_CLASSES}",
        "Launcher Type: SUN_STANDARD",
    ]
    actual = [record[2] for record in records if record[1] == b"arguments"]
    require(actual == [line.encode("ascii") for line in expected], f"JVM denial invocation differs: {control}")
    os_records = [record[2] for record in records if record[1].rstrip() == b"os"]
    processes = [
        int(match[1])
        for line in os_records
        if (match := re.fullmatch(rb"Initialized VM with process ID ([1-9][0-9]{0,9})", line))
    ]
    libraries = [
        line
        for line in os_records
        if line.startswith(b"shared library load of ") and line.endswith(b"/libjava.so was successful")
    ]
    require(
        processes == [runtime["pid"]]
        and libraries == [f"shared library load of {runtime_home}/lib/libjava.so was successful".encode("ascii")],
        f"JVM denial trace does not bind the measured process and private runtime: {control}",
    )


def read_process_output(path, expected):
    require(
        path.is_file() and not path.is_symlink() and path.stat().st_size <= OUTPUT_LIMIT,
        f"Missing or oversized JVM denial output: {path.name}",
    )
    with path.open("rb") as stream:
        data = stream.read(OUTPUT_LIMIT + 1)
    require(
        len(data) <= OUTPUT_LIMIT and sha_bytes(data) == digest(expected),
        f"JVM denial output digest differs: {path.name}",
    )
    return data


def verify_linux_jvm_denials(payload, proof):
    require(proof["target"] in {"linux-x64", "linux-arm64"}, "JVM denial observations require a Linux role")
    report = read_json(bounded_file(payload / STRICT_REPORT, OUTPUT_LIMIT), OUTPUT_LIMIT)
    exact(report, ("formatVersion", "binding", "controls"))
    expected_binding = canonical(binding(proof))
    require(
        type(report["formatVersion"]) is int
        and report["formatVersion"] == STRICT_FORMAT_VERSION
        and canonical(report["binding"]) == expected_binding,
        "JVM denial evidence belongs to another target or release input",
    )
    comparison = read_json(bounded_file(payload / COMPARISON, OUTPUT_LIMIT), OUTPUT_LIMIT)
    require(
        canonical(comparison["binding"]) == expected_binding,
        "JVM denial evidence does not correspond to the same workbook comparison",
    )
    installation = comparison["installation"]
    root = PurePosixPath(installation["root"])
    version = proof["identity"]["version"]
    require(
        root.is_absolute()
        and ".." not in root.parts
        and installation["jarSha256"] == proof["jarSha256"]
        and root.name == version + "-" + digest(proof["archive"]["sha256"])[7:],
        "JVM denial evidence must use the exact installed workbook generation",
    )
    runtime_home = str(root / "runtime")
    archive_name, _ = asset_names(version, proof["target"])
    require(proof["archive"]["path"] == archive_name, "JVM denial evidence names another archive")
    java_sha = runtime_executable_sha(payload / archive_name, version)
    controls = report["controls"]
    exact(controls, STRICT_CONTROLS)
    names = {STRICT_REPORT}
    for control, (feature, allow) in STRICT_CONTROLS.items():
        observed = controls[control]
        exact(observed, ("exitCode", "stdoutSha256", "stderrSha256", "vmSha256", "runtime"))
        exit_code = observed["exitCode"]
        require(type(exit_code) is int and exit_code == (0 if allow else 1), f"Unexpected JVM denial exit: {control}")
        paths = {ext: f"{STRICT_FOLDER}/{control}.{ext}" for ext in ("stdout", "stderr", "vm.log")}
        stdout = read_process_output(payload / paths["stdout"], observed["stdoutSha256"])
        stderr = read_process_output(payload / paths["stderr"], observed["stderrSha256"])
        trace = bounded_file(payload / paths["vm.log"], OUTPUT_LIMIT, digest(observed["vmSha256"]))
        verify_strict_trace(trace.read_bytes(), control, observed["runtime"], runtime_home, java_sha)
        verify_jvm_denial(CompletedProcess([], exit_code, stdout, stderr), feature, allow=allow)
        names.update(paths.values())
    return names, list(STRICT_CONTROLS)
