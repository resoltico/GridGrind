#!/usr/bin/env python3
"""Stage and verify the literal file inputs of the application image."""

import argparse
import shutil
import subprocess
import zipfile
from pathlib import Path

from release_tooling.release_candidate import CandidateError, require, sha_bytes, sha_file

RUNTIME_INPUTS = (
    "Dockerfile",
    "release/container-runtime.properties",
    "LICENSE",
    "PROJECT-NOTICE.md",
    "LICENSE-COMMERCIAL.md",
    "NOTICE",
    "PATENTS.md",
    "LICENSE-APACHE-2.0",
    "LICENSE-BSD-2-CLAUSE",
    "LICENSE-BSD-3-CLAUSE",
)
CORRESPONDING_INPUTS = RUNTIME_INPUTS + (
    "release_tooling/__init__.py",
    "release_tooling/stage_container.py",
    "release_tooling/prepare_container_sources.py",
    "release_tooling/release_candidate.py",
    "release_tooling/portable_targets.py",
    "release_tooling/github_release.py",
    "release_tooling/release_confirmation.py",
    "pyproject.toml",
)


def input_hashes(repository, commit):
    if commit is None:
        return {name: sha_file(repository / name) for name in RUNTIME_INPUTS}
    return {
        name: sha_bytes(
            subprocess.check_output(["git", "--no-replace-objects", "show", commit + ":" + name], cwd=repository)
        )
        for name in RUNTIME_INPUTS
    }


def require_jar(jar, expected_sha, version):
    require(jar.is_file() and not jar.is_symlink(), "Required container JAR is missing or unsafe")
    require(sha_file(jar) == expected_sha, "Container JAR SHA-256 differs from the retained input")
    with zipfile.ZipFile(jar) as archive:
        manifest = archive.read("META-INF/MANIFEST.MF").decode().splitlines()
        require(
            "Main-Class: dev.erst.gridgrind.cli.App" in manifest,
            "Container JAR does not declare the production launcher",
        )
        versions = [
            line.removeprefix("Implementation-Version: ")
            for line in manifest
            if line.startswith("Implementation-Version: ")
        ]
        require(
            len(versions) == 1 and versions[0] and (version is None or versions[0] == version),
            "Container JAR release version differs",
        )
        return versions[0]


def verify_context(context, sources, expected_sha, version):
    wanted = {*sources, "gridgrind.jar"}
    require(
        {path.relative_to(context).as_posix() for path in context.rglob("*") if not path.is_dir() or path.is_symlink()}
        == wanted,
        "Staged runtime context contains unexpected or missing inputs",
    )
    for name, digest in sources.items():
        path = context / name
        require(not path.is_symlink() and sha_file(path) == digest, "Staged runtime input differs: " + name)
    return require_jar(context / "gridgrind.jar", expected_sha, version)


def stage_context(repository, jar, context, expected_sha, version=None, commit=None):
    selected_version = require_jar(jar, expected_sha, version)
    sources = input_hashes(repository, commit)
    context.mkdir()
    try:
        for name in RUNTIME_INPUTS:
            target = context / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(repository / name, target)
        shutil.copyfile(jar, context / "gridgrind.jar")
        verify_context(context, sources, expected_sha, selected_version)
    except BaseException:
        shutil.rmtree(context)
        raise
    return selected_version


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("jar", type=Path)
    parser.add_argument("context", type=Path)
    args = parser.parse_args()
    try:
        require(args.jar.is_file(), "Required container JAR is missing")
        digest = sha_file(args.jar)
        version = stage_context(Path(__file__).resolve().parents[1], args.jar, args.context, digest)
    except (CandidateError, OSError, ValueError, KeyError, zipfile.BadZipFile) as error:
        parser.exit(1, f"{error}\n")
    print(version, digest.removeprefix("sha256:"))


if __name__ == "__main__":
    main()
