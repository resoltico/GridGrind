#!/usr/bin/env python3
"""Build and exercise a Linux portable package from a measured JAR."""

import argparse
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.portable_archive import PINS_FILE, ROOT, fetch_pinned_asset
from release_tooling.portable_linux import TARGETS
from release_tooling.portable_targets import asset_names
from release_tooling.release_candidate import (
    COMMIT,
    canonical,
    digest,
    exact,
    identity,
    read_json,
    require,
    sha_file,
    write_json,
)
from release_tooling.release_targets import reference, verify_retained_jar


def jar_version(jar):
    with zipfile.ZipFile(jar) as bundle:
        versions = [
            line.removeprefix("Implementation-Version: ")
            for line in bundle.read("META-INF/MANIFEST.MF").decode().splitlines()
            if line.startswith("Implementation-Version: ")
        ]
    require(len(versions) == 1, "Expected one implementation version from the retained JAR")
    return versions[0]


def release_input(args):
    record = read_json(args.release_input, 16 * 1024)
    exact(record, ("identity", "stage", "linuxStage", "linuxManifestSha256", "jar"))
    ident = identity(record["identity"])
    stage = reference(record["stage"])
    retained, jar = verify_retained_jar(args.jar_stage, ident, reference(record["linuxStage"]))
    require(
        stage["id"] != record["linuxStage"]["id"]
        and canonical(retained["jar"]) == canonical(record["jar"])
        and retained["linuxManifestSha256"] == record["linuxManifestSha256"],
        "The producer record differs from the downloaded retained JAR stage",
    )
    require(jar_version(jar) == ident["version"], "The retained JAR has another release version")
    return jar, retained["jar"]["sha256"], ident, stage


def run(args):
    if args.release_input is not None:
        require(
            args.jar_sha256 is None and args.workbook_image is not None,
            "Release role requires an authenticated stage and a native workbook image",
        )
        jar, jar_sha, ident, stage = release_input(args)
        source = ident["sourceCommit"]
        version = ident["version"]
    else:
        source = args.source_commit
        jar = args.jar_stage / "gridgrind.jar"
        jar_sha = digest(args.jar_sha256)
        require(
            sha_file(jar) == jar_sha
            and (args.jar_stage / "SHA256SUMS").read_text().split() == [jar_sha[7:], "gridgrind.jar"],
            "The rehearsal JAR differs from the producing job",
        )
        version = jar_version(jar)
    require(
        COMMIT.fullmatch(source)
        and subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=ROOT, text=True, timeout=30).strip() == source,
        "The checkout differs from the JAR-producing job",
    )
    args.work.mkdir()
    vendor = args.work / "vendor"
    assets = args.work / "assets"
    vendor.mkdir()
    assets.mkdir()
    pins = vendor_sources.runtime_pins(PINS_FILE)
    prefix = TARGETS[args.target][0]
    for kind, size in (("", int(pins[prefix + "BYTES"])), ("METADATA_", 1024**2), ("CHECKSUM_", 1024)):
        fetch_pinned_asset(pins[prefix + kind + "URL"], pins[prefix + kind + "SHA256"], size, vendor)
    archive_name, helper_name = asset_names(version, args.target)
    archive = assets / archive_name
    helper = assets / helper_name
    command = [sys.executable, "-B", "-m", "release_tooling.portable_linux"]
    inputs = [
        "--target",
        args.target,
        "--version",
        version,
        "--jar",
        str(jar),
        "--jar-sha256",
        jar_sha[7:],
        "--vendor-dir",
        str(vendor),
        "--archive",
        str(archive),
    ]
    subprocess.run([*command, "build", *inputs], check=True, timeout=300)
    archive_sha = sha_file(archive)
    subprocess.run(
        [*command, "installer", *inputs, "--archive-sha256", archive_sha[7:], "--installer", str(helper)],
        check=True,
        timeout=300,
    )
    installer_sha = sha_file(helper)
    shared = [
        "--target",
        args.target,
        "--assets",
        str(assets),
        "--jar-sha256",
        jar_sha,
        "--archive-sha256",
        archive_sha,
        "--installer-sha256",
        installer_sha,
    ]
    if args.release_input is not None:
        identity_path = args.work / "release-identity.json"
        stage_path = args.work / "release-stage.json"
        write_json(identity_path, ident)
        write_json(stage_path, stage)
        lifecycle_input = ["--stage", str(args.jar_stage)]
        workbook_input = ["--identity", str(identity_path), "--stage", str(stage_path)]
    else:
        lifecycle_input = ["--jar", str(jar), "--version", version]
        workbook_input = ["--rehearsal-version", version, "--source-commit", source]
    subprocess.run(
        [
            sys.executable,
            "-B",
            "-m",
            "release_tooling.qualify_linux_lifecycle",
            *lifecycle_input,
            *shared,
            "--image",
            args.image,
            "--output",
            str(args.work / "evidence"),
        ],
        check=True,
        timeout=300,
    )
    if args.workbook_image:
        output = args.work / "workbooks"
        subprocess.run(
            [
                sys.executable,
                "-B",
                "-m",
                "release_tooling.qualify_linux_workbooks",
                "--jar",
                str(jar),
                *workbook_input,
                *shared,
                "--image",
                args.workbook_image,
                "--output",
                str(output),
            ],
            check=True,
            timeout=600,
        )
        if args.release_input is not None:
            shutil.copytree(args.work / "evidence", output / "evidence/linux-lifecycle")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--jar-stage", type=Path, required=True)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--source-commit", help="Exact checkout of the rehearsal JAR-producing job")
    mode.add_argument("--release-input", type=Path, help="Authenticated release producer record from fetch-jar")
    parser.add_argument("--jar-sha256", help="Trusted measured JAR digest for a checkout rehearsal")
    parser.add_argument("--target", choices=TARGETS, required=True)
    parser.add_argument("--image", required=True)
    parser.add_argument("--workbook-image", help="Native compiler and font fixture")
    parser.add_argument("--work", type=Path, required=True)
    args = parser.parse_args()
    if args.release_input is None and args.jar_sha256 is None:
        parser.error("Checkout rehearsal requires --jar-sha256")
    run(args)


if __name__ == "__main__":
    main()
