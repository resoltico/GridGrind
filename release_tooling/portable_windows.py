#!/usr/bin/env python3
"""Build and independently verify Windows packages from pinned Liberica inputs."""

import argparse
import hashlib
import os
import shutil
import stat
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from release_tooling import liberica_inputs
from release_tooling.installer_build import CRT_LINK, MODULE, compile_go, package_pins
from release_tooling.installer_build import go_tool as go_tool
from release_tooling.portable_archive import (
    MAX_BYTES,
    ROOT,
    SHA,
    VERSION,
    encoded,
    require,
    retained_legal,
)
from release_tooling.portable_targets import TARGETS, asset_names, targets_for
from release_tooling.windows_redist_preflight import check_archive, require_system_crt

ROLE = "windows-package-rehearsal"
SCRIPT_LAUNCHER = ROOT / "release/portable-windows/gridgrind.cmd"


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


def win_build(tool, target, output, source, *flags):
    cell = TARGETS[target]
    compile_go(tool, cell.goos, cell.goarch, output, source, *flags)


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
            "verify",
            "--archive",
            archive.resolve(),
            "--target",
            facts["target"],
            "--version",
            facts["version"],
            "--bytes",
            str(facts["archiveBytes"]),
            "--sha256",
            facts["archiveSha256"],
            "--jar-sha256",
            facts["jarSha256"],
        ],
        cwd=MODULE,
        env=env,
        stdout=sys.stderr,
        check=True,
        timeout=180,
    )


def pack(package, output):
    entries = sorted(package.rglob("*"), key=lambda path: path.relative_to(package).as_posix())
    require_system_crt(item.relative_to(package.parent).as_posix() for item in entries)
    with zipfile.ZipFile(output, "x", allowZip64=False) as archive:
        for item in (package, *entries):
            name = item.relative_to(package.parent).as_posix()
            if item.is_dir():
                entry = zipfile.ZipInfo(name + "/")
                entry.create_system = 3
                entry.external_attr = (stat.S_IFDIR | 0o755) << 16 | 0x10
                archive.writestr(entry, b"")
            else:
                entry = zipfile.ZipInfo(name)
                entry.compress_type = zipfile.ZIP_DEFLATED
                # Python 3.12's streaming ZipFile.open takes the level from ZipInfo.
                entry._compresslevel = 6
                entry.create_system = 3
                entry.external_attr = (stat.S_IFREG | 0o644) << 16
                entry.file_size = item.stat().st_size
                with item.open("rb") as source, archive.open(entry, "w") as destination:
                    shutil.copyfileobj(source, destination)


def package(tool, target, version, jar, jar_sha, vendor_dir, work):
    image = work / ("gridgrind-" + version)
    (image / "bin").mkdir(parents=True)
    (image / "lib").mkdir()
    _, measured_jar = snapshot_file(jar, image / "lib/gridgrind.jar", MAX_BYTES, jar_sha)
    retained_legal(image / "lib/gridgrind.jar", version, image / "legal")
    vendor = work / "vendor"
    vendor.mkdir()
    runtime_identity = liberica_inputs.snapshot_runtime(target, vendor_dir, vendor, image / "runtime")
    crt_floor = runtime_identity["crtMinimum"]
    win_build(tool, target, image / "bin/gridgrind.exe", "./cmd/gridgrind", "-ldflags", f"-X {CRT_LINK}={crt_floor}")
    shutil.copyfile(SCRIPT_LAUNCHER, image / "bin/gridgrind.cmd")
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
    pins = package_pins(target, facts)
    win_build(
        tool,
        target,
        output,
        ".",
        "-ldflags",
        f"-X {CRT_LINK}={facts['runtime']['crtMinimum']} -X 'main.packagePins={pins}'",
    )
    with output.open("rb") as source:
        return {
            "name": output.name,
            "bytes": output.stat().st_size,
            "sha256": hashlib.file_digest(source, "sha256").hexdigest(),
        }


def validate_request(target, version, jar_sha):
    require(
        target in targets_for("windows")
        and len(version) <= 64
        and VERSION.fullmatch(version)
        and SHA.fullmatch(jar_sha),
        "Expected a supported Windows target, canonical version and trusted lowercase JAR digest",
    )


def build(target, version, jar, jar_sha, vendor_dir, output):
    validate_request(target, version, jar_sha)
    require(not os.path.lexists(output), "Choose a new Windows packaging rehearsal directory")
    with tempfile.TemporaryDirectory(prefix=".gridgrind-windows-", dir=output.parent) as scratch:
        work = Path(scratch)
        tool = go_tool()
        archive, facts = package(tool, target, version, jar, jar_sha, vendor_dir, work)
        verify_transport(tool, archive, facts)
        _, installer_name = asset_names(version, target)
        installer = work / installer_name
        installer_record = seal_installer(tool, target, facts, installer)
        corresponding = work / "corresponding-source"
        corresponding.mkdir()
        for name in (facts["runtime"]["sourceName"], facts["runtime"]["sbomName"]):
            (work / "vendor" / name).rename(corresponding / name)
        output.mkdir(mode=0o700)
        try:
            archive.rename(output / archive.name)
            installer.rename(output / installer.name)
            corresponding.rename(output / corresponding.name)
        except OSError:
            shutil.rmtree(output)
            raise
    return {**facts, "installer": installer_record}


def verify(target, version, archive, archive_sha, installer, jar, jar_sha, vendor_dir, work):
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
    check_archive(frozen)
    tool = go_tool()
    verify_transport(
        tool,
        frozen,
        {"target": target, "version": version, "archiveBytes": size, "archiveSha256": measured, "jarSha256": jar_sha},
    )
    _, facts = package(tool, target, version, jar, jar_sha, vendor_dir, work)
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
        command.add_argument("--target", choices=targets_for("windows"), required=True)
        command.add_argument("--version", required=True)
        command.add_argument("--jar", type=Path, required=True)
        command.add_argument("--jar-sha256", required=True)
        command.add_argument(
            "--vendor-dir", type=Path, required=True, help="Pinned Liberica JRE, source and SBOM files"
        )
    args = parser.parse_args()
    try:
        if args.command == "build":
            facts = build(args.target, args.version, args.jar, args.jar_sha256, args.vendor_dir, args.output)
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
                    args.vendor_dir,
                    Path(scratch),
                )
        sys.stdout.buffer.write(encoded(facts))
    except (OSError, EOFError, ValueError, KeyError, subprocess.SubprocessError, zipfile.BadZipFile) as error:
        parser.exit(1, f"Windows package rehearsal failed: {error}\n")


if __name__ == "__main__":
    main()
