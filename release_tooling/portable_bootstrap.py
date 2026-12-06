#!/usr/bin/env python3
"""Generate the fixed-tag POSIX install.sh from verified, staged portable payloads."""

import argparse
import shlex
import subprocess
import sys
import tarfile
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import quote

from release_tooling import portable_macos as macos
from release_tooling.portable_archive import MAX_BYTES, ROOT, SHA, VERSION, freeze_input, require
from release_tooling.portable_pair import verify_pair
from release_tooling.portable_targets import TARGETS, asset_names, targets_for, validate_target_selection
from release_tooling.release_candidate import read_json

TEMPLATE = ROOT / "release/portable-posix/install.sh"
MAX_HELPER = 16 * 1024**2
MAX_RECEIPT = 16 * 1024


def verify_target(assets, target, version, jar, jar_sha256, vendor_dir, work):
    cell = TARGETS[target]
    require(cell.goos in {"darwin", "linux"}, f"Unsupported POSIX bootstrap target {target}")
    platform = "mac" if cell.goos == "darwin" else "linux"
    package, helper = asset_names(version, target)
    receipt_name = macos.RECEIPT if platform == "mac" else target + ".json"
    receipt_path = freeze_input(assets / receipt_name, work / receipt_name, None, MAX_RECEIPT)
    receipt = read_json(receipt_path, MAX_RECEIPT)
    package_record = receipt["package"] if platform == "mac" else receipt
    helper_record = (
        {"name": receipt["installer"], "sha256": receipt["installerSha256"], "bytes": None}
        if platform == "mac"
        else receipt["installer"]
    )
    require(
        receipt["archive"] == package
        and helper_record["name"] == helper
        and package_record["version"] == version
        and package_record["jarSha256"] == jar_sha256
        and (platform == "mac" or package_record["target"] == target),
        f"Installer receipt differs from the intended release for {target}",
    )
    bindings = (
        ("helper", helper, helper_record["sha256"], helper_record["bytes"], MAX_HELPER),
        ("package", package, package_record["archiveSha256"], package_record["archiveBytes"], MAX_BYTES),
    )
    values = {"platform": platform}
    for role, name, expected, length, limit in bindings:
        require(SHA.fullmatch(expected), f"Invalid {role} digest for {target}")
        require(
            (role == "helper" and platform == "mac" and length is None)
            or (type(length) is int and 0 < length <= limit),
            f"Invalid {role} length for {target}",
        )
        frozen = freeze_input(assets / name, work / name, expected, limit, length)
        size = frozen.stat().st_size
        require(0 < size <= limit, f"Invalid {role} length for {target}")
        values.update({role: name, role + "_size": str(size), role + "_sha": expected})
    inputs = work / "inputs"
    inputs.mkdir()
    measured = verify_pair(
        target,
        version,
        work / package,
        package_record["archiveSha256"],
        work / helper,
        jar,
        jar_sha256,
        vendor_dir,
        inputs,
    )
    require(measured == receipt, f"Portable receipt differs from the independently verified {target} build")
    return values


def format_bootstrap(version, verified, *, targets=None):
    family = targets_for("darwin", "linux")
    selected = family if targets is None else validate_target_selection(targets, family)
    require(selected and set(verified) == set(selected), "Incomplete POSIX target inventory")
    base = "https://github.com/resoltico/GridGrind/releases/download/" + quote("v" + version, safe="")
    branches = []
    for target in selected:
        cell = TARGETS[target]
        system = "Darwin" if cell.goos == "darwin" else "Linux"
        values = verified[target]
        assignments = "\n".join(f"        {key}={shlex.quote(value)}" for key, value in values.items())
        branches.append(f"    {system}:{cell.uname_machine})\n{assignments} ;;")
    text = TEMPLATE.read_text()
    require(text.count("# TARGETS") == text.count("# RELEASE URL") == 1, "Invalid bootstrap template")
    return text.replace("# TARGETS", "\n".join(branches)).replace("# RELEASE URL", "base=" + shlex.quote(base))


def render(version, assets, jar, jar_sha256, vendor_dir):
    require(len(version) <= 64 and VERSION.fullmatch(version), "Expected a canonical release version")
    require(SHA.fullmatch(jar_sha256), "Expected a trusted retained JAR SHA-256")
    verified = {}
    with tempfile.TemporaryDirectory(prefix="gridgrind-bootstrap-") as scratch:
        scratch = Path(scratch)
        retained = freeze_input(jar, scratch / "gridgrind.jar", jar_sha256, MAX_BYTES)
        for target in targets_for("darwin", "linux"):
            work = scratch / target
            work.mkdir()
            verified[target] = verify_target(assets, target, version, retained, jar_sha256, vendor_dir, work)
    return format_bootstrap(version, verified)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", required=True)
    parser.add_argument("--assets", type=Path, required=True)
    parser.add_argument("--jar", type=Path, required=True)
    parser.add_argument("--jar-sha256", required=True)
    parser.add_argument("--vendor-dir", type=Path, required=True)
    args = parser.parse_args()
    try:
        sys.stdout.write(render(args.version, args.assets, args.jar, args.jar_sha256, args.vendor_dir))
    except (
        OSError,
        EOFError,
        KeyError,
        TypeError,
        ValueError,
        subprocess.SubprocessError,
        tarfile.TarError,
        zipfile.BadZipFile,
    ) as error:
        parser.exit(1, f"POSIX bootstrap generation failed: {error}\n")


if __name__ == "__main__":
    main()
