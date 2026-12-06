#!/usr/bin/env python3
"""Exercise the released Apple Silicon install against a distinct sealed candidate."""

import argparse
import json
import subprocess
import tempfile
from pathlib import Path

from release_tooling.portable_archive import MAX_BYTES, VERSION, check_file, freeze_input, require
from release_tooling.portable_macos import INSTALLER, RECEIPT, require_native_host
from release_tooling.release_candidate import read_json, write_json

PREVIOUS_VERSION = "0.79.0"
PREVIOUS_ARCHIVE = "gridgrind-0.79.0-macos-arm64.tar.gz"
PREVIOUS_ASSETS = {
    PREVIOUS_ARCHIVE: (102545388, "862e25ecfdf13106e26af7b9d82851a0a956342c8850a83387c78ba8283693d7"),
    INSTALLER: (33732, "6691d8f491d6b8372194785eb2fc525aa41a9fccb4ea17c935ff98bbb593985d"),
}
PREVIOUS_JAR = "009a169745ddc69739fa5ccdd71d9dc98aa7e152bcd9cd0be0da8df2b2d10ff4"


def verify_evidence(record, candidate, receipt_sha):
    observations = record.get("observations", {})
    require(
        record.get("previousAssets") == {name: list(pin) for name, pin in PREVIOUS_ASSETS.items()}
        and record.get("candidateReceiptSha256") == receipt_sha
        and record.get("removedWithoutArchives") is True
        and set(observations) == {"previous", "upgraded", "reinstalled", "downgraded"},
        "Missing exact installer lifecycle evidence",
    )
    for label, expected_version, jar in (
        ("previous", PREVIOUS_VERSION, PREVIOUS_JAR),
        ("downgraded", PREVIOUS_VERSION, PREVIOUS_JAR),
        ("upgraded", candidate["version"], candidate["jarSha256"]),
        ("reinstalled", candidate["version"], candidate["jarSha256"]),
    ):
        row = observations[label]
        require(
            row.get("version") == expected_version
            and row.get("jarSha256") == jar
            and isinstance(row.get("selector"), str)
            and row["selector"]
            and type(row.get("selectorInode")) is int
            and row["selectorInode"] > 0,
            f"Lifecycle executable identity differs for {label}",
        )
    require(
        observations["previous"]["selector"] == observations["downgraded"]["selector"]
        and observations["upgraded"] == observations["reinstalled"]
        and observations["previous"]["selector"] != observations["upgraded"]["selector"],
        "Lifecycle did not switch and reuse the expected generations",
    )


def qualify(candidate, receipt_sha, previous, evidence):
    require_native_host()
    receipt = candidate / RECEIPT
    check_file(receipt, receipt_sha)
    record = read_json(receipt, 16 * 1024)
    version = record["package"]["version"]
    archive_name = f"gridgrind-{version}-macos-arm64.tar.gz"
    require(
        len(version) <= 64
        and VERSION.fullmatch(version)
        and version != PREVIOUS_VERSION
        and record["archive"] == archive_name
        and Path(archive_name).name == archive_name
        and record["installer"] == INSTALLER,
        "Expected a distinct Apple Silicon candidate with the canonical asset names",
    )
    evidence.mkdir()
    with tempfile.TemporaryDirectory(dir="/private/tmp", prefix="gridgrind-macos-lifecycle-") as scratch:
        scratch = Path(scratch)
        old = scratch / "previous"
        new = scratch / "candidate"
        home = scratch / "qualification home"
        for folder in (old, new, home):
            folder.mkdir(mode=0o700)
        for name, (size, expected) in PREVIOUS_ASSETS.items():
            freeze_input(previous / name, old / name, expected, size, size)
        new_archive = freeze_input(
            candidate / archive_name,
            new / archive_name,
            record["package"]["archiveSha256"],
            MAX_BYTES,
            record["package"]["archiveBytes"],
        )
        new_helper = freeze_input(candidate / INSTALLER, new / INSTALLER, record["installerSha256"], 1024 * 1024)
        bin_dir = home / ".local" / "bin"
        # The published v0.79.0 script requires the default bin to exist.
        bin_dir.mkdir(parents=True)
        caller = home / "caller-owned.txt"
        caller.write_bytes(b"GridGrind native lifecycle caller witness\n")
        environment = {"HOME": str(home), "PATH": "/nonexistent", "JAVA_HOME": "/broken-host-java"}
        launcher = bin_dir / "gridgrind"
        observations = {}

        def invoke(label, argv):
            process = subprocess.run(argv, cwd=home, env=environment, capture_output=True, timeout=120)
            (evidence / (label + ".stdout")).write_bytes(process.stdout)
            (evidence / (label + ".stderr")).write_bytes(process.stderr)
            process.check_returncode()
            return process.stdout

        def install(label, helper, archive, expected_version, jar_sha):
            invoke(label + "-install", ["/bin/sh", helper, "--archive", archive])
            require(launcher.is_symlink(), "Expected one active portable launcher")
            generation = launcher.resolve().parents[1]
            require(
                generation.is_relative_to(bin_dir / ".gridgrind-install" / "generations"),
                "Launcher resolves outside the owned generations",
            )
            check_file(generation / "lib/gridgrind.jar", jar_sha)
            result = json.loads(invoke(label + "-version", [launcher, "version", "--format", "structured"]))
            require(result.get("version") == expected_version, "The active launcher ran the wrong release")
            observations[label] = {
                "version": expected_version,
                "jarSha256": jar_sha,
                "selector": str(launcher.readlink()),
                "selectorInode": launcher.lstat().st_ino,
            }

        install("previous", old / INSTALLER, old / PREVIOUS_ARCHIVE, PREVIOUS_VERSION, PREVIOUS_JAR)
        install("upgraded", new_helper, new_archive, version, record["package"]["jarSha256"])
        install("reinstalled", new_helper, new_archive, version, record["package"]["jarSha256"])
        require(observations["upgraded"] == observations["reinstalled"], "Reinstall changed the active selector")
        install("downgraded", old / INSTALLER, old / PREVIOUS_ARCHIVE, PREVIOUS_VERSION, PREVIOUS_JAR)
        require(
            observations["previous"]["selector"] == observations["downgraded"]["selector"],
            "Downgrade did not reuse the original installed generation",
        )
        (old / PREVIOUS_ARCHIVE).unlink()
        new_archive.unlink()
        for label in ("removed", "removed-again"):
            invoke(label, ["/bin/sh", new_helper, "--uninstall"])
            require(
                not list(bin_dir.iterdir()) and caller.read_bytes() == b"GridGrind native lifecycle caller witness\n",
                "Archiveless removal changed caller files or left installed entries",
            )
        write_json(
            evidence / "lifecycle.json",
            {
                "previousAssets": PREVIOUS_ASSETS,
                "candidateReceiptSha256": receipt_sha,
                "observations": observations,
                "removedWithoutArchives": True,
            },
        )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--candidate", type=Path, required=True)
    parser.add_argument("--receipt-sha256", required=True)
    parser.add_argument("--previous", type=Path, required=True)
    parser.add_argument("--evidence", type=Path, required=True)
    args = parser.parse_args()
    qualify(args.candidate, args.receipt_sha256, args.previous, args.evidence)


if __name__ == "__main__":
    main()
