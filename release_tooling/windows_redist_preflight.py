#!/usr/bin/env python3
"""Bind native Microsoft CRT observations to a rehearsal ZIP without evaluating redistribution rights."""

import argparse
import hashlib
import json
import re
import sys
import tempfile
import zipfile
from pathlib import Path, PurePosixPath, PureWindowsPath

from release_tooling.portable_archive import MAX_BYTES, MAX_MEMBERS, SHA, VERSION, encoded, require
from release_tooling.portable_windows import CRT_NAME, snapshot_file

TARGETS = {"windows-x64": "x64", "windows-arm64": "arm64"}
CRT_ROLES = {"MSVCP_DLL": "msvcp140.dll", "MSVCR_DLL": "vcruntime140.dll", "VCRUNTIME_1_DLL": "vcruntime140_1.dll"}
SDK_NAME = re.compile(r"(?:api-ms-win-[a-z0-9_-]+|ucrtbase)\.dll")
EVIDENCE_FIELDS = {
    "inputRole",
    "inputPath",
    "runtimePath",
    "sha256",
    "fileVersion",
    "authenticodeStatus",
    "signatureType",
    "certificateSubject",
    "certificateThumbprint",
}
MSVC_VERSION = re.compile(r"14\.([0-9]{1,2})\.([0-9]{1,8})(?:\.([0-9]{1,8}))?")
MAX_EVIDENCE_BYTES = 1024**2
MAX_DLL_BYTES = 64 * 1024**2


def version_tuple(text):
    match = MSVC_VERSION.fullmatch(text)
    require(match is not None, "Expected a full Microsoft v14 toolset or CRT file version")
    return tuple(int(part or "0") for part in match.groups())


def check_origin(row, name, arch, toolset):
    path = PureWindowsPath(row["inputPath"])
    require(
        path.is_absolute()
        and re.fullmatch(r"[A-Za-z]:", path.drive)
        and ".." not in path.parts
        and path.name.lower() == name,
        f"Microsoft CRT origin does not name the exact file: {name}",
    )
    tail = "\\".join(part.lower() for part in path.parts[1:-1])
    role = row["inputRole"]
    if role in CRT_ROLES:
        require(
            CRT_ROLES[role] == name
            and re.search(rf"(?:^|\\)vc\\redist\\msvc\\14\.[0-9]+\.[0-9]+\\{arch}\\microsoft\.vc[0-9]+\.crt$", tail),
            f"Expected the {arch} Visual Studio REDIST CRT directory for {name}",
        )
        require(version_tuple(row["fileVersion"]) >= toolset, f"{name} is older than the selected MSVC toolset")
    else:
        require(
            role == "UCRT_DLL_DIR"
            and SDK_NAME.fullmatch(name)
            and re.search(rf"(?:^|\\)10\\redist\\(?:(?:[0-9]+\.){{3}}[0-9]+\\)?ucrt\\dlls\\{arch}$", tail),
            f"Expected the {arch} Windows SDK REDIST UCRT directory for {name}",
        )


def read_evidence(stream, trusted_sha, arch, toolset):
    contents = stream.read(MAX_EVIDENCE_BYTES + 1)
    require(
        len(contents) <= MAX_EVIDENCE_BYTES and hashlib.sha256(contents).hexdigest() == trusted_sha,
        "Microsoft CRT evidence differs from the trusted runner observation",
    )
    rows = {}
    for line in contents.splitlines():
        pairs = json.loads(line, object_pairs_hook=list)
        require(
            isinstance(pairs, list)
            and len(pairs) == len(EVIDENCE_FIELDS)
            and all(isinstance(pair, tuple) and isinstance(pair[1], str) and pair[1] for pair in pairs),
            "Expected one native Microsoft CRT observation per JSON line",
        )
        row = dict(pairs)
        require(set(row) == EVIDENCE_FIELDS, "Missing or duplicate native Microsoft CRT observation fields")
        name = row["runtimePath"].removeprefix("bin/")
        require(
            row["runtimePath"] == f"bin/{name}"
            and CRT_NAME.fullmatch(name)
            and name not in rows
            and SHA.fullmatch(row["sha256"]),
            "Invalid or duplicate Microsoft CRT observation",
        )
        check_origin(row, name, arch, toolset)
        require(
            row["authenticodeStatus"] == "Valid"
            and row["signatureType"] in ("Authenticode", "Catalog")
            and re.search(r"(?:^|,\s*)O=Microsoft Corporation(?:,|$)", row["certificateSubject"])
            and re.fullmatch(r"[0-9a-fA-F]{40}", row["certificateThumbprint"]),
            f"The native runner did not establish a valid Microsoft signature for {name}",
        )
        rows[name] = row
    expected = {"msvcp140.dll", "vcruntime140.dll"}
    if arch == "x64":
        expected.update(("vcruntime140_1.dll", "ucrtbase.dll"))
    require(expected.issubset(rows), "The runner observation omits required Windows CRT files")
    return rows


def check_archive(archive, boundary, expected):
    with zipfile.ZipFile(archive) as source:
        members = source.infolist()
        require(len(members) <= MAX_MEMBERS, "Windows rehearsal ZIP contains excessive entries")
        found = set()
        for member in members:
            path = PurePosixPath(member.filename)
            name = path.name.lower()
            if not CRT_NAME.fullmatch(name):
                continue
            require(
                member.filename == boundary + name
                and name not in found
                and name in expected
                and 0 < member.file_size <= MAX_DLL_BYTES,
                f"Unexpected, misplaced, or duplicate Windows CRT file: {member.filename}",
            )
            with source.open(member) as stream:
                digest = hashlib.file_digest(stream, "sha256").hexdigest()
            require(
                digest == expected[name]["sha256"], f"Packaged CRT SHA-256 differs from the native observation: {name}"
            )
            found.add(name)
    require(found == expected.keys(), "Windows rehearsal ZIP omits a CRT file from the native observation")


def preflight(target, version, toolset_version, archive, archive_sha, inventory, inventory_sha):
    require(
        target in TARGETS
        and len(version) <= 64
        and VERSION.fullmatch(version)
        and SHA.fullmatch(archive_sha)
        and SHA.fullmatch(inventory_sha),
        "Expected an exact Windows target, package version, and trusted ZIP and evidence digests",
    )
    with inventory.open("rb") as evidence:
        rows = read_evidence(evidence, inventory_sha, TARGETS[target], version_tuple(toolset_version))
    with tempfile.TemporaryDirectory(prefix="gridgrind-windows-crt-") as scratch:
        verified = Path(scratch) / "candidate.zip"
        snapshot_file(archive, verified, MAX_BYTES, archive_sha)
        check_archive(verified, f"gridgrind-{version}/runtime/bin/", rows)
    return {
        "role": "windows-crt-file-evidence",
        "target": target,
        "version": version,
        "archiveSha256": archive_sha,
        "runnerEvidenceSha256": inventory_sha,
        "msvcToolsetVersion": toolset_version,
        "files": [rows[name] for name in sorted(rows)],
        "redistributionApproval": "not-evaluated",
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--target", required=True, choices=TARGETS)
    parser.add_argument("--version", required=True)
    parser.add_argument("--msvc-toolset", required=True, help="Independently recorded MSVC v14 toolset version")
    parser.add_argument("--archive", type=Path, required=True, help="Already verified local Windows package ZIP")
    parser.add_argument("--archive-sha256", required=True, help="Trusted SHA-256 of the verified ZIP")
    parser.add_argument(
        "--runner-evidence", type=Path, required=True, help="Native Authenticode observation JSON lines"
    )
    parser.add_argument("--runner-evidence-sha256", required=True, help="Trusted SHA-256 of the native observation")
    args = parser.parse_args()
    try:
        report = preflight(
            args.target,
            args.version,
            args.msvc_toolset,
            args.archive,
            args.archive_sha256,
            args.runner_evidence,
            args.runner_evidence_sha256,
        )
        sys.stdout.buffer.write(encoded(report))
    except (OSError, EOFError, ValueError, zipfile.BadZipFile) as error:
        parser.exit(1, f"Windows CRT file evidence failed: {error}\n")


if __name__ == "__main__":
    main()
