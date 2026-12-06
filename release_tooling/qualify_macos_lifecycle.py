#!/usr/bin/env python3
"""Verify the published macOS layout is refused and qualify the detached native installer."""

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
PREVIOUS_INSTALLER = "install-gridgrind-macos-arm64.sh"
PREVIOUS_ASSETS = {
    PREVIOUS_ARCHIVE: (102545388, "862e25ecfdf13106e26af7b9d82851a0a956342c8850a83387c78ba8283693d7"),
    PREVIOUS_INSTALLER: (33732, "6691d8f491d6b8372194785eb2fc525aa41a9fccb4ea17c935ff98bbb593985d"),
}
PREVIOUS_JAR = "009a169745ddc69739fa5ccdd71d9dc98aa7e152bcd9cd0be0da8df2b2d10ff4"


def names_previous_layout(diagnostic):
    return (
        isinstance(diagnostic, str)
        and "/.local/bin/.gridgrind-install" in diagnostic
        and f"v{PREVIOUS_VERSION}" in diagnostic
        and f"{PREVIOUS_INSTALLER} --uninstall" in diagnostic
    )


def verify_evidence(record, candidate, receipt_sha):
    observations = record.get("observations", {})
    refusals = record.get("legacyRefusals", {})
    require(
        record.get("previousAssets") == {name: list(pin) for name, pin in PREVIOUS_ASSETS.items()}
        and record.get("candidateReceiptSha256") == receipt_sha
        and record.get("removalMessages") == ["GridGrind was removed.", "GridGrind is not installed."]
        and set(refusals) == {"install", "uninstall"}
        and all(names_previous_layout(diagnostic) for diagnostic in refusals.values())
        and set(observations) == {"previous", "after-refusal", "installed", "reinstalled"},
        "Missing exact installer lifecycle evidence",
    )
    for label, expected_version, jar in (
        ("previous", PREVIOUS_VERSION, PREVIOUS_JAR),
        ("after-refusal", PREVIOUS_VERSION, PREVIOUS_JAR),
        ("installed", candidate["version"], candidate["jarSha256"]),
        ("reinstalled", candidate["version"], candidate["jarSha256"]),
    ):
        row = observations[label]
        require(
            row.get("version") == expected_version
            and row.get("jarSha256") == jar
            and isinstance(row.get("generation"), str)
            and row["generation"]
            and type(row.get("activationInode")) is int
            and row["activationInode"] > 0,
            f"Lifecycle executable identity differs for {label}",
        )
    require(
        observations["previous"] == observations["after-refusal"]
        and observations["installed"] == observations["reinstalled"]
        and observations["previous"]["generation"] != observations["installed"]["generation"],
        "Lifecycle changed a refused installation or reactivated an identical candidate",
    )


def qualify(candidate, receipt_sha, previous, evidence):
    require_native_host()
    receipt = candidate / RECEIPT
    check_file(receipt, receipt_sha)
    record = read_json(receipt, 16 * 1024)
    package = record["package"]
    version = package["version"]
    archive_name = f"gridgrind-{version}-macos-arm64.tar.gz"
    require(
        len(version) <= 64
        and VERSION.fullmatch(version)
        and record["archive"] == archive_name
        and Path(archive_name).name == archive_name
        and record["installer"] == INSTALLER,
        "Expected an Apple Silicon candidate with the canonical asset names",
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
            candidate / archive_name, new / archive_name, package["archiveSha256"], MAX_BYTES, package["archiveBytes"]
        )
        new_helper = freeze_input(candidate / INSTALLER, new / INSTALLER, record["installerSha256"], 16 * 1024 * 1024)
        new_helper.chmod(0o700)
        bin_dir = home / ".local/bin"
        bin_dir.mkdir(parents=True)
        data = home / ".local/share/gridgrind"
        caller = home / "caller-owned.txt"
        before = b"GridGrind native lifecycle caller witness\n"
        caller.write_bytes(before)
        other_command = bin_dir / "caller-command"
        profile = home / ".zshrc"
        for owned_by_caller in (other_command, profile):
            owned_by_caller.write_bytes(before)
        environment = {"HOME": str(home), "PATH": "/nonexistent", "JAVA_HOME": "/broken-host-java"}
        launcher = bin_dir / "gridgrind"
        legacy = bin_dir / ".gridgrind-install"
        observations = {}

        def invoke(label, argv, status=0):
            process = subprocess.run(argv, cwd=home, env=environment, capture_output=True, timeout=120)
            (evidence / (label + ".stdout")).write_bytes(process.stdout)
            (evidence / (label + ".stderr")).write_bytes(process.stderr)
            if status == 0:
                process.check_returncode()
            else:
                require(process.returncode == status, f"Unexpected installer exit status for {label}")
            return process

        def observe(label, expected_version, jar_sha, generation, activation):
            require(launcher.is_symlink() and activation.is_symlink(), "Expected an active portable launcher")
            require(launcher.resolve().parents[1] == generation, "Launcher resolves outside the expected generation")
            check_file(generation / "lib/gridgrind.jar", jar_sha)
            result = json.loads(invoke(label + "-version", [launcher, "version", "--format", "structured"]).stdout)
            require(result.get("version") == expected_version, "The active launcher ran the wrong release")
            observations[label] = {
                "version": expected_version,
                "jarSha256": jar_sha,
                "generation": str(generation),
                "activationInode": activation.lstat().st_ino,
            }

        previous_archive = old / PREVIOUS_ARCHIVE
        previous_helper = old / PREVIOUS_INSTALLER
        invoke("previous-install", ["/bin/sh", previous_helper, "--archive", previous_archive])
        previous_generation = legacy / "generations" / f"{PREVIOUS_VERSION}-{PREVIOUS_ASSETS[PREVIOUS_ARCHIVE][1]}"
        observe("previous", PREVIOUS_VERSION, PREVIOUS_JAR, previous_generation, launcher)
        refusals = {}
        for mode, args in (("install", ["--archive", new_archive]), ("uninstall", [])):
            rejected = invoke("legacy-refusal-" + mode, [new_helper, mode, *args], status=1)
            refusals[mode] = rejected.stderr.decode("utf-8").strip()
            require(names_previous_layout(refusals[mode]), f"The installer did not give the legacy remedy for {mode}")
            require(not data.exists() and not data.parent.exists(), "Legacy refusal wrote to the new data directory")
        observe("after-refusal", PREVIOUS_VERSION, PREVIOUS_JAR, previous_generation, launcher)
        require(
            observations["previous"] == observations["after-refusal"], "Legacy refusal changed a running installation"
        )
        previous_archive.unlink()
        invoke("previous-uninstall", ["/bin/sh", previous_helper, "--uninstall"])
        require(not legacy.exists() and not launcher.is_symlink(), "The published remedy left the old layout in place")

        generation = data / "generations" / f"{version}-{package['archiveSha256']}"
        for label in ("installed", "reinstalled"):
            invoke(label + "-install", [new_helper, "install", "--archive", new_archive])
            observe(label, version, package["jarSha256"], generation, data / "active")
        require(observations["installed"] == observations["reinstalled"], "Reinstall changed the active selector")
        new_archive.unlink()
        messages = []
        for label, message in (
            ("removed", "GridGrind was removed."),
            ("removed-again", "GridGrind is not installed."),
        ):
            result = invoke(label, [new_helper, "uninstall"])
            require(result.stdout.decode("utf-8").strip() == message, f"Wrong removal message for {label}")
            require(
                list(bin_dir.iterdir()) == [other_command]
                and (not data.exists() or not list(data.iterdir()))
                and all(path.read_bytes() == before for path in (caller, other_command, profile)),
                "Archiveless removal changed caller files or left installed entries",
            )
            messages.append(message)
        write_json(
            evidence / "lifecycle.json",
            {
                "previousAssets": PREVIOUS_ASSETS,
                "candidateReceiptSha256": receipt_sha,
                "observations": observations,
                "legacyRefusals": refusals,
                "removalMessages": messages,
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
