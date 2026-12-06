#!/usr/bin/env python3
"""Run the released-to-current Apple Silicon lifecycle on the native CI baseline."""

import argparse
import subprocess
import sys
import zipfile
from pathlib import Path

from release_tooling.release_candidate import COMMIT, digest, require, sha_file
from release_tooling.release_macos import (
    fetch_runtimes,
    qualify_installer_controls,
    qualify_lifecycle,
    require_macos_baseline,
)
from release_tooling.release_sources import git


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--jar-stage", type=Path, required=True)
    parser.add_argument("--source-commit", required=True)
    parser.add_argument("--jar-sha256", required=True)
    parser.add_argument("--work", type=Path, required=True)
    args = parser.parse_args()
    require_macos_baseline()
    require(
        COMMIT.fullmatch(args.source_commit) and git("rev-parse", "HEAD").decode().strip() == args.source_commit,
        "The rehearsal checkout differs from the producing job",
    )
    jar = args.jar_stage / "gridgrind.jar"
    jar_sha = digest(args.jar_sha256)
    require(
        sha_file(jar) == jar_sha
        and (args.jar_stage / "SHA256SUMS").read_text().split() == [jar_sha[7:], "gridgrind.jar"],
        "The rehearsal JAR differs from the producing job",
    )
    with zipfile.ZipFile(jar) as bundle:
        versions = [
            line.removeprefix("Implementation-Version: ")
            for line in bundle.read("META-INF/MANIFEST.MF").decode().splitlines()
            if line.startswith("Implementation-Version: ")
        ]
    require(len(versions) == 1, "Expected one implementation version from the rehearsal JAR")
    args.work.mkdir()
    vendor, jdk = fetch_runtimes(args.work)
    products = args.work / "candidate"
    subprocess.run(
        [
            sys.executable,
            "-B",
            "-m",
            "release_tooling.portable_macos",
            "build",
            "--version",
            versions[0],
            "--jar",
            str(jar),
            "--jar-sha256",
            jar_sha[7:],
            "--vendor-dir",
            str(vendor),
            "--output",
            str(products),
        ],
        check=True,
        timeout=300,
    )
    receipt_sha = sha_file(products / "portable-candidate.json")[7:]
    evidence = args.work / "evidence"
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
            evidence,
        ],
        check=True,
        timeout=900,
    )
    qualify_lifecycle(products, receipt_sha, args.work, evidence)
    qualify_installer_controls(evidence)
    print("Passed published v0.79.0 refusal and the candidate lifecycle on native macOS 15.")


if __name__ == "__main__":
    main()
