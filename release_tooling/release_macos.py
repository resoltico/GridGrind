#!/usr/bin/env python3
"""Produce the qualified Apple Silicon portable role from the retained application JAR."""

import argparse
import platform
import re
import shutil
import subprocess
import sys
from pathlib import Path

from release_tooling import portable_archive as archives
from release_tooling import portable_macos_evidence as macos_evidence
from release_tooling import prepare_container_sources as vendor_sources
from release_tooling import qualify_macos_lifecycle as lifecycle
from release_tooling.portable_targets import TARGETS, asset_names
from release_tooling.release_candidate import (
    read_json,
    require,
    sha_file,
    write_json,
)
from release_tooling.release_sources import git
from release_tooling.release_targets import RECEIPT, read_release_input, verify_host


def fetch_runtimes(work):
    cell = TARGETS["macos-arm64"]
    pins = vendor_sources.runtime_pins(cell.runtime_pins)
    prefix = cell.runtime_pin_prefix
    vendor = work / "vendor"
    vendor.mkdir()
    for kind, limit in (("", int(pins[prefix + "BYTES"])), ("METADATA_", 1024**2), ("CHECKSUM_", 1024)):
        archives.fetch_pinned_asset(pins[prefix + kind + "URL"], pins[prefix + kind + "SHA256"], limit, vendor)
    jdk = archives.fetch_pinned_asset(pins[prefix + "JDK_URL"], pins[prefix + "JDK_SHA256"], 256 * 1024**2, vendor)
    metadata_file = archives.fetch_pinned_asset(
        pins[prefix + "JDK_METADATA_URL"], pins[prefix + "JDK_METADATA_SHA256"], 1024**2, vendor
    )
    metadata = read_json(metadata_file)
    require(
        metadata.get("os") == "mac"
        and metadata.get("arch") == cell.vendor_arch
        and metadata.get("binary_type") == "jdk",
        "Reference JDK platform differs",
    )
    vendor_sources.verify_vendor_build_metadata(metadata, pins, pins[prefix + "JDK_SHA256"])
    # This is the exact hash-checked upstream JDK, with vendor bundle metadata and symlinks.
    jdk_root = work / "reference-jdk"
    jdk_root.mkdir()
    subprocess.run(["/usr/bin/tar", "-xf", jdk, "-C", jdk_root], check=True, timeout=120)
    home = jdk_root / ("jdk-" + pins["TEMURIN_VERSION"]) / "Contents/Home"
    require((home / "bin/java").is_file(), "Expected pinned reference JDK layout")
    return vendor, home


def qualify_lifecycle(products, receipt_sha, work, evidence):
    previous = work / "published-macos"
    previous.mkdir()
    base = f"https://github.com/resoltico/GridGrind/releases/download/v{lifecycle.PREVIOUS_VERSION}"
    for name, (size, expected) in lifecycle.PREVIOUS_ASSETS.items():
        archives.fetch_pinned_asset(f"{base}/{name}", expected, size, previous)
    lifecycle.qualify(products, receipt_sha, previous, evidence / "lifecycle")


def qualify_installer_controls(evidence):
    with (evidence / "installer-controls.log").open("xb") as log:
        subprocess.run(
            ["go", "-C", "release/installer", "test", "-count=1", "-v", "./..."],
            stdout=log,
            stderr=subprocess.STDOUT,
            check=True,
            timeout=300,
        )


def retain_native_role(output, products, proof, retained):
    observed, _, _ = macos_evidence.verify_observations(proof, products / macos_evidence.RECEIPT)
    verify_host("macos-arm64", observed["host"])
    output.mkdir(mode=0o700)
    version = retained["identity"]["version"]
    archive, installer = asset_names(version, "macos-arm64")
    for name in (archive, installer, macos_evidence.RECEIPT):
        shutil.copyfile(products / name, output / name)
    for name in macos_evidence.FILES:
        destination = output / macos_evidence.FOLDER / name
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(proof / name, destination)
    assets = {
        name: {"path": name, "size": (output / name).stat().st_size, "sha256": sha_file(output / name)}
        for name in (archive, installer)
    }
    write_json(
        output / RECEIPT,
        {
            "formatVersion": 2,
            "identity": retained["identity"],
            "target": "macos-arm64",
            "stage": retained["stage"],
            "jarSha256": retained["jar"]["sha256"],
            "host": observed["host"],
            "archive": assets[archive],
            "installer": assets[installer],
        },
    )


def require_macos_baseline():
    cell = TARGETS["macos-arm64"]
    require(
        platform.system().lower() == cell.goos
        and platform.machine() == cell.machine
        and re.fullmatch(cell.release, platform.mac_ver()[0]),
        f"Expected native {cell.runner} runner",
    )
    require(
        subprocess.check_output(["/usr/sbin/spctl", "--status"], text=True).strip() == "assessments enabled",
        "Expected standard enabled macOS assessments for download qualification",
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--jar-stage", type=Path, required=True)
    parser.add_argument("--release-input", type=Path, required=True)
    parser.add_argument("--work", type=Path, required=True)
    args = parser.parse_args()
    require_macos_baseline()
    jar, retained = read_release_input(args.release_input, args.jar_stage)
    ident = retained["identity"]
    require(
        git("rev-parse", "HEAD").decode().strip() == ident["sourceCommit"]
        and not git("status", "--porcelain", "--untracked-files=all").strip(),
        "The Apple Silicon worker needs a clean checkout of the retained JAR's source",
    )
    args.work.mkdir(mode=0o700)
    vendor, jdk = fetch_runtimes(args.work)
    products = args.work / "portable"
    command = [sys.executable, "-B", "-m", "release_tooling.portable_macos"]
    inputs = [
        "--version",
        ident["version"],
        "--jar",
        str(jar),
        "--jar-sha256",
        retained["jar"]["sha256"][7:],
        "--vendor-dir",
        str(vendor),
        "--output",
        str(products),
    ]
    subprocess.run([*command, "build", *inputs], check=True, timeout=300)
    receipt_sha = sha_file(products / "portable-candidate.json")[7:]
    subprocess.run([*command, "verify", *inputs, "--receipt-sha256", receipt_sha], check=True, timeout=300)
    proof = args.work / "qualification"
    subprocess.run(
        [
            sys.executable,
            "-B",
            "-m",
            "release_tooling.qualify_portable_macos",
            "--candidate",
            products,
            "--receipt-sha256",
            receipt_sha,
            "--jdk-home",
            jdk,
            "--evidence",
            proof,
        ],
        check=True,
        timeout=900,
    )
    qualify_lifecycle(products, receipt_sha, args.work, proof)
    qualify_installer_controls(proof)
    (proof / "acquisition.txt").write_text(
        "assessments enabled\n"
        "GitHub Actions HTTPS download, exact service ZIP digest verified.\n"
        "Fresh macOS runner. The saved native installer was tested with 0700 permissions.\n"
        "Browser quarantine is outside this qualified acquisition route.\n"
    )
    require(
        not git("status", "--porcelain", "--untracked-files=all").strip(),
        "Portable qualification changed source inputs",
    )
    retain_native_role(args.work / "native-role", products, proof, retained)


if __name__ == "__main__":
    main()
