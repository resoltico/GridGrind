#!/usr/bin/env python3
"""Build and independently verify Windows rehearsal packages from measured runtime inputs."""

import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path

from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.portable_archive import (
    MAX_BYTES,
    MAX_MEMBERS,
    ROOT,
    SHA,
    VERSION,
    encoded,
    require,
    retained_legal,
)
from release_tooling.portable_targets import asset_names

TARGETS = {"windows-x64": ("amd64", "x86_64"), "windows-arm64": ("arm64", "aarch64")}
MODULE = ROOT / "release/portable-windows/archive"
ROLE = "windows-package-rehearsal"
NOTICE_NAMES = ("LICENSE", "ADDITIONAL_LICENSE_INFO", "ASSEMBLY_EXCEPTION")
SOURCE_PATCH = MODULE.parent / "openjdk-source.patch"
CRT_NAME = re.compile(
    r"(?:api-ms-win-|ext-ms-win-|ucrt|msvcp|msvcr|vcruntime|vccorlib|concrt|vcomp|mfc|atl)[a-z0-9_-]*\.dll"
)
CRT_FLOOR = re.compile(r"14\.[0-9]{1,2}\.[0-9]{1,5}(?:\.[0-9]{1,5})?")
CRT_LINK = "gridgrind/windows-archive/internal/systemcrt.minimum"


@dataclass(frozen=True)
class RuntimeInput:
    root: Path
    source: str
    source_patch_sha256: str
    inventory_sha256: str
    crt_minimum: str


def ordinary(info):
    return not stat.S_ISLNK(info.st_mode) and not (
        getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
    )


def snapshot_file(source, destination, limit, expected=None):
    """Copy and measure opened bytes without accepting a substituted file or special node."""
    before = source.lstat()
    require(
        ordinary(before) and stat.S_ISREG(before.st_mode) and 0 <= before.st_size <= limit,
        f"Missing, indirect or oversized Windows package input: {source.name}",
    )
    flags = os.O_RDONLY | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_NONBLOCK", 0) | getattr(os, "O_BINARY", 0)
    checksum = hashlib.sha256()
    with os.fdopen(os.open(source, flags), "rb") as current:
        opened = os.fstat(current.fileno())
        require(
            ordinary(opened)
            and stat.S_ISREG(opened.st_mode)
            and os.path.samestat(before, opened)
            and opened.st_size == before.st_size,
            f"Windows package input changed: {source.name}",
        )
        length = 0
        with destination.open("xb") as output:
            while block := current.read(1024 * 1024):
                length += len(block)
                require(length <= before.st_size, f"Windows package input grew: {source.name}")
                output.write(block)
                checksum.update(block)
    digest = checksum.hexdigest()
    require(
        length == before.st_size and (expected is None or digest == expected),
        f"Windows package input length or SHA-256 differs: {source.name}",
    )
    return length, digest


def snapshot_runtime(runtime, target, destination):
    require(
        re.fullmatch(r"[0-9a-f]{40}", runtime.source)
        and SHA.fullmatch(runtime.source_patch_sha256)
        and SHA.fullmatch(runtime.inventory_sha256),
        "Expected an independently trusted Windows runtime source, backport and inventory digest",
    )
    require(
        not destination.resolve().is_relative_to(runtime.root.resolve()),
        "Keep Windows package staging outside the runtime input",
    )
    pending = [runtime.root]
    rows = {}
    total = 0
    while pending:
        source = pending.pop()
        info = source.lstat()
        relative = source.relative_to(runtime.root)
        name = relative.as_posix()
        output = destination / relative
        require(ordinary(info) and len(rows) < MAX_MEMBERS, f"Invalid or excessive runtime entries: {name}")
        if stat.S_ISDIR(info.st_mode):
            output.mkdir()
            rows[name] = None
            with os.scandir(source) as children:
                for child in children:
                    require(len(rows) + len(pending) < MAX_MEMBERS, "Excessive Windows runtime entries")
                    pending.append(Path(child.path))
        else:
            require(
                not CRT_NAME.fullmatch(source.name.lower()),
                f"Microsoft runtime DLL must come from the Windows system directory: {name}",
            )
            length, digest = snapshot_file(source, output, MAX_BYTES - total)
            rows[name] = (length, digest)
            total += length
    # This is the inventory encoding measured by the source-build rehearsal.
    measured = hashlib.sha256(json.dumps(rows, sort_keys=True, separators=(",", ":")).encode()).hexdigest()
    require(measured == runtime.inventory_sha256, "Windows runtime inventory differs from the trusted measurement")
    require(
        rows.get("release") and 0 < rows["release"][0] <= 256 * 1024,
        "Missing or oversized Windows runtime release identity",
    )
    release = vendor_sources.release_properties((destination / "release").read_text(encoding="utf-8"))
    require(
        release.get("SOURCE") == f".:git:{runtime.source}+"
        and release.get("OS_NAME") == "Windows"
        and release.get("OS_ARCH") == TARGETS[target][1]
        and release.get("JAVA_RUNTIME_VERSION"),
        "Windows runtime does not identify the trusted source build and architecture",
    )
    patch = rows.get(SOURCE_PATCH.name)
    require(
        patch and patch[1] == runtime.source_patch_sha256,
        "Windows runtime is missing the exact corresponding-source backport",
    )
    for notice in NOTICE_NAMES:
        entry = rows.get(f"legal/java.base/{notice}")
        require(entry and 0 < entry[0] <= 1024 * 1024, f"Missing or oversized Windows runtime notice: {notice}")
    require(
        CRT_FLOOR.fullmatch(runtime.crt_minimum) and all(int(part) <= 65535 for part in runtime.crt_minimum.split(".")),
        "Expected the Windows runtime’s selected Microsoft v14 toolset version",
    )
    return {
        "crtMinimum": runtime.crt_minimum,
        "sourceCommit": runtime.source,
        "sourcePatchSha256": runtime.source_patch_sha256,
        "inventorySha256": measured,
        "version": release["JAVA_RUNTIME_VERSION"],
    }


def go_tool():
    go = shutil.which("go")
    require(go is not None, "Install the pinned Go toolchain before building Windows packages")
    pin = re.search(r"^go ([0-9.]+)$", (MODULE / "go.mod").read_text(), re.MULTILINE).group(1)
    env = dict(
        os.environ,
        CGO_ENABLED="0",
        GOAMD64="v1",
        GOARM64="v8.0",
        GOTOOLCHAIN="local",
        GOWORK="off",
        GOENV="off",
        GOFLAGS="",
        GOEXPERIMENT="",
    )
    for key in ("GOOS", "GOARCH"):
        env.pop(key, None)
    observed = subprocess.check_output([go, "version"], env=env, text=True, timeout=30).split()
    require(observed[:3] == ["go", "version", f"go{pin}"], f"Expected Go {pin}")
    return [go], env


def win_build(tool, target, output, source, *flags):
    go, env = tool
    subprocess.run(
        [*go, "build", "-mod=readonly", "-trimpath", "-buildvcs=false", *flags, "-o", output.resolve(), source],
        cwd=MODULE,
        env={**env, "GOOS": "windows", "GOARCH": TARGETS[target][0]},
        check=True,
        timeout=180,
    )


def verify_transport(tool, archive, facts):
    go, env = tool
    subprocess.run(
        [
            *go,
            "run",
            "-mod=readonly",
            "-trimpath",
            "-buildvcs=false",
            ".",
            "-archive",
            archive.resolve(),
            "-target",
            facts["target"],
            "-version",
            facts["version"],
            "-bytes",
            str(facts["archiveBytes"]),
            "-sha256",
            facts["archiveSha256"],
            "-jar-sha256",
            facts["jarSha256"],
        ],
        cwd=MODULE,
        env=env,
        stdout=sys.stderr,
        check=True,
        timeout=180,
    )


def pack(package, output):
    with zipfile.ZipFile(output, "x", allowZip64=False) as archive:
        for item in (package, *sorted(package.rglob("*"), key=lambda path: path.relative_to(package).as_posix())):
            name = item.relative_to(package.parent).as_posix()
            if item.is_dir():
                entry = zipfile.ZipInfo(name + "/")
                entry.create_system = 3
                entry.external_attr = (stat.S_IFDIR | 0o755) << 16 | 0x10
                archive.writestr(entry, b"")
            else:
                entry = zipfile.ZipInfo(name)
                entry.create_system = 3
                entry.external_attr = (stat.S_IFREG | 0o644) << 16
                entry.file_size = item.stat().st_size
                with item.open("rb") as source, archive.open(entry, "w") as destination:
                    shutil.copyfileobj(source, destination)


def package(tool, target, version, jar, jar_sha, runtime, work):
    image = work / ("gridgrind-" + version)
    (image / "bin").mkdir(parents=True)
    (image / "lib").mkdir()
    _, measured_jar = snapshot_file(jar, image / "lib/gridgrind.jar", MAX_BYTES, jar_sha)
    retained_legal(image / "lib/gridgrind.jar", version, image / "legal")
    runtime_identity = snapshot_runtime(runtime, target, image / "runtime")
    win_build(
        tool, target, image / "bin/gridgrind.exe", "./cmd/gridgrind", "-ldflags", f"-X {CRT_LINK}={runtime.crt_minimum}"
    )
    archive_name, _ = asset_names(version, target)
    archive = work / archive_name
    pack(image, archive)
    with archive.open("rb") as source:
        digest = hashlib.file_digest(source, "sha256").hexdigest()
    return archive, {
        "role": ROLE,
        "version": version,
        "target": target,
        "archive": archive.name,
        "archiveBytes": archive.stat().st_size,
        "archiveSha256": digest,
        "jarSha256": measured_jar,
        "runtime": runtime_identity,
    }


def seal_installer(tool, target, facts, output):
    pins = (
        encoded(
            {
                "target": target,
                "version": facts["version"],
                "bytes": facts["archiveBytes"],
                "archiveSha256": facts["archiveSha256"],
                "jarSha256": facts["jarSha256"],
            }
        )
        .decode("ascii")
        .strip()
    )
    win_build(
        tool,
        target,
        output,
        ".",
        "-ldflags",
        f"-X {CRT_LINK}={facts['runtime']['crtMinimum']} -X main.qualifyMarkedArchives=yes "
        f"-X 'main.packagePins={pins}'",
    )
    with output.open("rb") as source:
        return {
            "name": output.name,
            "bytes": output.stat().st_size,
            "sha256": hashlib.file_digest(source, "sha256").hexdigest(),
        }


def validate_request(target, version, jar_sha):
    require(
        target in TARGETS and len(version) <= 64 and VERSION.fullmatch(version) and SHA.fullmatch(jar_sha),
        "Expected a supported Windows target, canonical version and trusted lowercase JAR digest",
    )


def build(target, version, jar, jar_sha, runtime, output):
    validate_request(target, version, jar_sha)
    require(not os.path.lexists(output), "Choose a new Windows packaging rehearsal directory")
    with tempfile.TemporaryDirectory(prefix=".gridgrind-windows-", dir=output.parent) as scratch:
        work = Path(scratch)
        tool = go_tool()
        archive, facts = package(tool, target, version, jar, jar_sha, runtime, work)
        verify_transport(tool, archive, facts)
        _, installer_name = asset_names(version, target)
        installer = work / installer_name
        installer_record = seal_installer(tool, target, facts, installer)
        output.mkdir(mode=0o700)
        try:
            archive.rename(output / archive.name)
            installer.rename(output / installer.name)
        except OSError:
            shutil.rmtree(output)
            raise
    return {**facts, "installer": installer_record}


def verify(target, version, archive, archive_sha, installer, jar, jar_sha, runtime, work):
    validate_request(target, version, jar_sha)
    archive_name, installer_name = asset_names(version, target)
    require(
        archive.name == archive_name and installer.name == installer_name and SHA.fullmatch(archive_sha),
        "Expected canonical Windows asset names and trusted ZIP digest",
    )
    inputs = work / "received"
    inputs.mkdir()
    frozen = inputs / archive_name
    size, measured = snapshot_file(archive, frozen, MAX_BYTES, archive_sha)
    tool = go_tool()
    verify_transport(
        tool,
        frozen,
        {"target": target, "version": version, "archiveBytes": size, "archiveSha256": measured, "jarSha256": jar_sha},
    )
    _, facts = package(tool, target, version, jar, jar_sha, runtime, work)
    require(
        (facts["archiveBytes"], facts["archiveSha256"]) == (size, measured),
        "Windows archive differs from the package rebuilt from the trusted JAR and runtime",
    )
    expected = seal_installer(tool, target, facts, work / installer_name)
    snapshot_file(installer, inputs / installer_name, expected["bytes"], expected["sha256"])
    return {**facts, "installer": expected}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    produce = commands.add_parser("build")
    produce.add_argument("--output", type=Path, required=True)
    check = commands.add_parser("verify")
    check.add_argument("--archive", type=Path, required=True)
    check.add_argument("--archive-sha256", required=True)
    check.add_argument("--installer", type=Path, required=True)
    for command in (produce, check):
        command.add_argument("--target", choices=TARGETS, required=True)
        command.add_argument("--version", required=True)
        command.add_argument("--jar", type=Path, required=True)
        command.add_argument("--jar-sha256", required=True)
        command.add_argument("--runtime", type=Path, required=True, help="Private source-built OpenJDK JRE tree")
        command.add_argument("--runtime-source", required=True, help="Trusted exact OpenJDK source commit")
        command.add_argument(
            "--runtime-source-patch-sha256", required=True, help="Trusted SHA-256 of the corresponding-source backport"
        )
        command.add_argument("--runtime-crt-minimum", required=True, help="Exact selected MSVC v14 toolset version")
        command.add_argument(
            "--runtime-inventory-sha256", required=True, help="Independently trusted runtime inventory digest"
        )
    args = parser.parse_args()
    runtime = RuntimeInput(
        args.runtime,
        args.runtime_source,
        args.runtime_source_patch_sha256,
        args.runtime_inventory_sha256,
        args.runtime_crt_minimum,
    )
    try:
        if args.command == "build":
            facts = build(args.target, args.version, args.jar, args.jar_sha256, runtime, args.output)
        else:
            with tempfile.TemporaryDirectory(prefix="gridgrind-verify-windows-") as scratch:
                facts = verify(
                    args.target,
                    args.version,
                    args.archive,
                    args.archive_sha256,
                    args.installer,
                    args.jar,
                    args.jar_sha256,
                    runtime,
                    Path(scratch),
                )
        sys.stdout.buffer.write(encoded(facts))
    except (OSError, EOFError, ValueError, KeyError, subprocess.SubprocessError, zipfile.BadZipFile) as error:
        parser.exit(1, f"Windows package rehearsal failed: {error}\n")


if __name__ == "__main__":
    main()
