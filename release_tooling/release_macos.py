#!/usr/bin/env python3
"""Qualify and seal the exact retained Linux delivery on native Apple Silicon."""

import argparse
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

from release_tooling import portable_archive as archives
from release_tooling import portable_macos_evidence as macos_evidence
from release_tooling import prepare_container_sources as vendor_sources
from release_tooling import qualify_macos_lifecycle as lifecycle
from release_tooling.release_candidate import (
    LINUX_STAGE,
    PORTABLE_RECEIPT,
    PORTABLE_SUITE,
    Github,
    candidate,
    canonical,
    inventory,
    load_delivery,
    portable_asset_names,
    read_json,
    require,
    sha_bytes,
    sha_file,
    write_json,
)
from release_tooling.release_delivery import begin
from release_tooling.release_pair import download_role
from release_tooling.release_sources import git, source_projection, working_input_hashes
from release_tooling.release_targets import RECEIPT, fetch_retained_jar, verify_host


def fetch_portable_runtime(work):
    pins = vendor_sources.runtime_pins(archives.PINS_FILE)
    key = "TEMURIN_MAC_ARM64"
    vendor = work / "vendor"
    vendor.mkdir()
    for suffix, limit in (("", int(pins[key + "_BYTES"])), ("_METADATA", 1024**2), ("_CHECKSUM", 1024)):
        archives.fetch_pinned_asset(pins[key + suffix + "_URL"], pins[key + suffix + "_SHA256"], limit, vendor)
    return vendor


def fetch_runtimes(work):
    pins = vendor_sources.runtime_pins(archives.PINS_FILE)
    key = "TEMURIN_MAC_ARM64"
    vendor = fetch_portable_runtime(work)
    jdk = archives.fetch_pinned_asset(pins[key + "_JDK_URL"], pins[key + "_JDK_SHA256"], 256 * 1024**2, vendor)
    metadata_file = archives.fetch_pinned_asset(
        pins[key + "_JDK_METADATA_URL"], pins[key + "_JDK_METADATA_SHA256"], 1024**2, vendor
    )
    metadata = read_json(metadata_file)
    require(
        metadata.get("os") == "mac" and metadata.get("arch") == "aarch64" and metadata.get("binary_type") == "jdk",
        "Reference JDK platform differs",
    )
    vendor_sources.verify_vendor_build_metadata(metadata, pins, pins[key + "_JDK_SHA256"])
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


def bind(delivery, stage, products, proof, service, retained):
    version = stage["identity"]["version"]
    assets = delivery / "assets"
    evidence = delivery / "evidence"
    _, comparisons, count = macos_evidence.verify_observations(proof, products / macos_evidence.RECEIPT)
    for name in portable_asset_names(version):
        require(not (assets / name).exists(), "Linux stage already contains portable assets")
        shutil.copyfile(products / name, assets / name)
    shutil.copyfile(products / "portable-candidate.json", delivery / PORTABLE_RECEIPT)
    portable_evidence = evidence / "portable-macos"
    shutil.copytree(proof, portable_evidence)
    write_json(portable_evidence / "linux-stage-service.json", service)
    write_json(portable_evidence / "retained-jar-service.json", retained)
    (assets / "SHA256SUMS").write_text(
        "".join(sha_file(p)[7:] + "  " + p.name + "\n" for p in sorted(assets.iterdir()) if p.name != "SHA256SUMS")
    )
    (delivery / (LINUX_STAGE + ".json")).unlink()
    stage["role"] = "delivery"
    stage["checks"]["suites"].append(
        {
            "id": PORTABLE_SUITE,
            "status": "PASS",
            "tests": len(comparisons) + 7 + count,
            "failures": 0,
            "errors": 0,
            "skipped": 0,
            "evidence": [
                PORTABLE_RECEIPT,
                "evidence/portable-macos/identity.json",
                "evidence/portable-macos/installed.json",
                "evidence/portable-macos/installer-controls.log",
                "evidence/portable-macos/linux-stage-service.json",
                "evidence/portable-macos/retained-jar-service.json",
                "evidence/portable-macos/lifecycle/lifecycle.json",
            ],
        }
    )
    stage["checks"]["negativeControls"].append("evidence/portable-macos/native-denial.stdout")
    stage["inventory"] = inventory(delivery)
    stage["inventorySha256"] = sha_bytes(canonical(stage["inventory"]))
    write_json(delivery / "candidate.json", stage)
    candidate(delivery)


def retain_native_role(output, products, proof, retained):
    observed, _, _ = macos_evidence.verify_observations(proof, products / macos_evidence.RECEIPT)
    verify_host("macos-arm64", observed["host"])
    output.mkdir(mode=0o700)
    version = retained["identity"]["version"]
    archive, installer = portable_asset_names(version)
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
    require(
        platform.system() == "Darwin" and platform.machine() == "arm64" and platform.mac_ver()[0].split(".")[0] == "15",
        "Expected Apple Silicon macOS 15 runner",
    )
    require(
        subprocess.check_output(["/usr/sbin/spctl", "--status"], text=True).strip() == "assessments enabled",
        "Expected standard enabled macOS assessments for download qualification",
    )


def verify_download(delivery, work):
    require_macos_baseline()
    manifest = candidate(delivery)
    work.mkdir()
    products = work / "portable"
    products.mkdir()
    version = manifest["identity"]["version"]
    for name in portable_asset_names(version):
        shutil.copyfile(delivery / "assets" / name, products / name)
    shutil.copyfile(delivery / PORTABLE_RECEIPT, products / "portable-candidate.json")
    vendor, jdk = fetch_runtimes(work)
    receipt_sha = sha_file(products / "portable-candidate.json")[7:]
    subprocess.run(
        [
            sys.executable,
            "-B",
            "-m",
            "release_tooling.portable_macos",
            "verify",
            "--version",
            version,
            "--jar",
            delivery / "assets/gridgrind.jar",
            "--jar-sha256",
            sha_file(delivery / "assets/gridgrind.jar")[7:],
            "--vendor-dir",
            vendor,
            "--output",
            products,
            "--receipt-sha256",
            receipt_sha,
        ],
        check=True,
        timeout=300,
    )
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
            work / "qualification",
        ],
        check=True,
        timeout=900,
    )
    qualify_lifecycle(products, receipt_sha, work, work / "qualification")
    print("Exact downloaded delivery passed command-line installation with macOS assessments enabled.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--downloaded-delivery", type=Path)
    parser.add_argument("--version")
    parser.add_argument("--source")
    parser.add_argument("--linux-id", type=int)
    parser.add_argument("--linux-digest")
    parser.add_argument("--retained-id", type=int)
    parser.add_argument("--retained-digest")
    parser.add_argument("--work", type=Path, required=True)
    args = parser.parse_args()
    prepare_inputs = (
        args.version,
        args.source,
        args.linux_id,
        args.linux_digest,
        args.retained_id,
        args.retained_digest,
    )
    if args.downloaded_delivery is not None:
        require(not any(prepare_inputs), "Choose exactly one release operation")
        return verify_download(args.downloaded_delivery, args.work)
    require(all(prepare_inputs), "Missing trusted release stage inputs")
    require_macos_baseline()
    ident = begin(args.version, args.source)
    args.work.mkdir()
    delivery = args.work / "delivery"
    api = Github(ident["repository"], os.environ["GH_TOKEN"])
    transport_sha = "sha256:" + args.linux_digest.removeprefix("sha256:")
    retained_sha = "sha256:" + args.retained_digest.removeprefix("sha256:")
    retained_dir = args.work / "retained-jar"
    retained = fetch_retained_jar(
        api,
        ident,
        {"id": args.retained_id, "digest": retained_sha},
        {"id": args.linux_id, "digest": transport_sha},
        retained_dir,
    )
    service = download_role(api, ident, args.linux_id, transport_sha, LINUX_STAGE, delivery)
    delivery.with_suffix(".zip").unlink()
    stage = load_delivery(delivery, LINUX_STAGE)
    require(
        stage["identity"] == ident
        and stage["inputHashes"] == working_input_hashes(args.source, source_projection(args.source)),
        "Linux stage differs from the trusted macOS checkout",
    )
    require(
        sha_file(delivery / (LINUX_STAGE + ".json")) == retained["linuxManifestSha256"]
        and sha_file(delivery / "assets/gridgrind.jar") == retained["jar"]["sha256"],
        "Linux delivery differs from the measured JAR artifact",
    )
    vendor, jdk = fetch_runtimes(args.work)
    products = args.work / "portable"
    jar = retained_dir / "gridgrind.jar"
    command = [sys.executable, "-B", "-m", "release_tooling.portable_macos"]
    inputs = [
        "--version",
        args.version,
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
    with (proof / "installer-controls.log").open("wb") as log:
        subprocess.run(
            [
                sys.executable,
                "-B",
                "-m",
                "unittest",
                "discover",
                "-s",
                "release_tooling/tests",
                "-p",
                "test_portable_macos.py",
                "-v",
            ],
            stdout=log,
            stderr=subprocess.STDOUT,
            check=True,
            timeout=300,
        )
    (proof / "acquisition.txt").write_text(
        "assessments enabled\n"
        "GitHub Actions HTTPS download, exact service ZIP digest verified.\n"
        "Fresh macOS runner. The saved installer was tested with 0644 permissions.\n"
        "Browser quarantine is outside this qualified acquisition route.\n"
    )
    require(
        not git("status", "--porcelain", "--untracked-files=all").strip(),
        "Portable qualification changed source inputs",
    )
    bind(delivery, stage, products, proof, service, retained)
    retain_native_role(args.work / "native-role", products, proof, retained)


if __name__ == "__main__":
    main()
