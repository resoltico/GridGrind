#!/usr/bin/env python3
"""Render saved or interactive Windows acquisition from a trusted release inventory."""

import argparse
import re
import sys
import tempfile
from pathlib import Path
from urllib.parse import quote, urlsplit

from release_tooling.portable_archive import MAX_BYTES, ROOT, SHA, VERSION, freeze_input, require
from release_tooling.portable_targets import TARGETS, asset_names, targets_for, validate_target_selection

MAX_HELPER = 16 * 1024**2
MAX_CHECKSUMS = 16 * 1024
TEMPLATE = ROOT / "release/portable-windows/bootstrap/install.ps1"
CHECKSUM_LINE = re.compile(r"([a-f0-9]{64})  ([A-Za-z0-9_.+\-]+)")


def checksum_inventory(source, work, expected):
    frozen = freeze_input(source, work / "SHA256SUMS", expected, MAX_CHECKSUMS)
    contents = frozen.read_text(encoding="ascii")
    checksums = {}
    for line in contents.splitlines():
        match = CHECKSUM_LINE.fullmatch(line)
        require(match is not None, "Invalid release checksum record")
        digest, name = match.groups()
        require(name not in checksums, f"Duplicate release checksum for {name}")
        checksums[name] = digest
    return checksums


def executable_machine(path):
    with path.open("rb") as binary:
        dos = binary.read(64)
        require(len(dos) == 64 and dos[:2] == b"MZ", f"Missing installer DOS header: {path.name}")
        offset = int.from_bytes(dos[60:64], "little")
        require(64 <= offset <= 1024**2, f"Invalid installer PE offset: {path.name}")
        binary.seek(offset)
        header = binary.read(26)
        require(
            len(header) == 26 and header[:4] == b"PE\x00\x00" and header[24:26] == b"\x0b\x02",
            f"Invalid installer PE32+ header: {path.name}",
        )
        return int.from_bytes(header[4:6], "little")


def verified_assets(version, assets, work, checksums, targets):
    result = {}
    for target in targets:
        machine = TARGETS[target].pe_machine
        archive, helper = asset_names(version, target)
        require(archive in checksums and helper in checksums, f"Missing release assets for {target}")
        result[target] = {}
        for role, name, maximum in (("Helper", helper, MAX_HELPER), ("Archive", archive, MAX_BYTES)):
            frozen = freeze_input(assets / name, work / name, checksums[name], maximum)
            length = frozen.stat().st_size
            require(length > 0, f"Empty release asset: {name}")
            if role == "Helper":
                require(executable_machine(frozen) == machine, f"Wrong installer PE architecture: {name}")
            else:
                with frozen.open("rb") as source:
                    require(source.read(4) == b"PK\x03\x04", f"Missing package ZIP header: {name}")
            result[target][role] = (name, length, checksums[name])
    return result


def render(version, assets, inventory_digest, *, paste=False, uninstall=False, rehearsal_url=None, targets=None):
    require(SHA.fullmatch(inventory_digest), "Expected the trusted lowercase SHA-256 of SHA256SUMS")
    validate_version(version)
    selected = _windows_targets(targets)
    with tempfile.TemporaryDirectory(prefix="gridgrind-windows-bootstrap-") as scratch:
        work = Path(scratch)
        checksums = checksum_inventory(assets / "SHA256SUMS", work, inventory_digest)
        verified = verified_assets(version, assets, work, checksums, selected)
    return format_bootstrap(
        version, verified, paste=paste, uninstall=uninstall, rehearsal_url=rehearsal_url, targets=selected
    )


def validate_version(version):
    require(len(version) <= 64 and VERSION.fullmatch(version), "Expected a canonical release version")


def rehearsal_base(value):
    # This URL becomes a PowerShell string literal and a Windows attachment origin.
    require(
        re.fullmatch(r"https://[A-Za-z0-9.-]+(?::[0-9]{1,5})?(?:/[A-Za-z0-9_.-]+)*/?", value)
        and all(part not in (".", "..") for part in urlsplit(value).path.split("/")),
        "Expected an HTTPS rehearsal directory URL with no credentials, query, fragment or dot segments",
    )
    port = urlsplit(value).port
    require(port != 0, "Invalid HTTPS rehearsal port")
    return value.rstrip("/")


def _windows_targets(targets):
    family = targets_for("windows")
    return family if targets is None else validate_target_selection(targets, family)


def format_bootstrap(version, verified, *, paste=False, uninstall=False, rehearsal_url=None, targets=None):
    validate_version(version)
    require(paste or not uninstall, "Specify uninstall mode only for the pasted block")
    selected = _windows_targets(targets)
    require(selected and set(verified) == set(selected), "Incomplete Windows target inventory")
    base = "https://github.com/resoltico/GridGrind/releases/download/" + quote("v" + version, safe="")
    if rehearsal_url is not None:
        base = rehearsal_base(rehearsal_url)
    lines = ["$releasePins = @{"]
    for target in selected:
        records = verified[target]
        archive, helper = asset_names(version, target)
        require(set(records) == {"Helper", "Archive"}, f"Incomplete Windows asset inventory for {target}")
        lines.append(f"    '{target}' = @{{")
        for role, expected, limit in (("Helper", helper, MAX_HELPER), ("Archive", archive, MAX_BYTES)):
            name, length, digest = records[role]
            require(
                name == expected and type(length) is int and 0 < length <= limit and SHA.fullmatch(digest),
                f"Wrong Windows {role.lower()} identity for {target}",
            )
            url = base + "/" + quote(name, safe="")
            lines.append(
                f"        {role} = @{{ Name = '{name}'; Url = '{url}'; Bytes = {length}; Sha256 = '{digest}' }}"
            )
        lines.append("    }")
    lines.append("}")
    template = TEMPLATE.read_text(encoding="ascii")
    require(
        template.count("# RELEASE_PINS") == template.count("# INSTALLER_EXIT") == 1,
        "Invalid Windows bootstrap template",
    )
    bound = template.replace("# RELEASE_PINS", "\n".join(lines))
    if paste:
        end = (
            "$global:LASTEXITCODE = $installerExit\n"
            'if ($installerExit -ne 0) { throw "GridGrind installer returned exit code $installerExit." }'
        )
        arguments = " uninstall" if uninstall else ""
        body = bound.replace("# INSTALLER_EXIT", end)
        return f"& {{\n{body}}}{arguments}\n"
    return bound.replace("# INSTALLER_EXIT", "exit $installerExit")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", required=True)
    parser.add_argument("--assets", type=Path, required=True)
    parser.add_argument("--checksums-sha256", required=True)
    parser.add_argument("--paste", action="store_true")
    parser.add_argument("--uninstall", action="store_true")
    parser.add_argument("--rehearsal-url", help="Private HTTPS directory with the exact verified desktop test assets")
    args = parser.parse_args()
    try:
        sys.stdout.write(
            render(
                args.version,
                args.assets,
                args.checksums_sha256,
                paste=args.paste,
                uninstall=args.uninstall,
                rehearsal_url=args.rehearsal_url,
            )
        )
    except (OSError, ValueError) as error:
        parser.exit(1, f"Windows bootstrap generation failed: {error}\n")


if __name__ == "__main__":
    main()
