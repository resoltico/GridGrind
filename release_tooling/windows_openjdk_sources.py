#!/usr/bin/env python3
"""Bundle the exact corresponding source for the Windows OpenJDK rehearsal."""

import argparse
import io
import os
import re
import shutil
import subprocess
import tarfile
import tempfile
from pathlib import Path

from release_tooling.release_candidate import COMMIT, CandidateError, canonical, require, sha_bytes, sha_file
from release_tooling.release_sources import git

RECIPE = "scripts/rehearse-windows-openjdk.sh"
WORKFLOW = ".github/workflows/windows-openjdk-rehearsal.yml"
PATCH = "release/portable-windows/openjdk-source.patch"
STAGE = "scripts/stage-windows-openjdk-runtime.ps1"
UPSTREAM = "openjdk-source.tar.gz"
NOTICES = ("LICENSE", "ADDITIONAL_LICENSE_INFO", "ASSEMBLY_EXCEPTION")


def pin(recipe, name, digits):
    values = re.findall(rf"^{name}=([0-9a-f]{{{digits}}})$", recipe, re.MULTILINE)
    require(len(values) == 1, f"The selected Windows recipe needs one literal {name} pin")
    return values[0]


def openjdk_notices(archive, commit):
    prefix = f"jdk27u-{commit}/"
    wanted = {prefix + name: "openjdk-notices/" + name for name in NOTICES}
    files = {}
    with tarfile.open(archive, mode="r|gz") as source:
        for member in source:
            if member.name not in wanted:
                continue
            require(member.isfile() and 0 < member.size <= 1024 * 1024, "Invalid pinned OpenJDK notice")
            files[wanted.pop(member.name)] = source.extractfile(member).read()
            if not wanted:
                return files
    raise CandidateError("A corresponding-source notice is missing from the pinned OpenJDK archive")


def add_member(output, name, stream, length):
    member = tarfile.TarInfo(name)
    member.size = length
    member.mode = 0o644
    output.addfile(member, stream)


def bundle(revision, archive, output):
    require(COMMIT.fullmatch(revision), "Select the full GridGrind revision that built the Windows runtime")
    require(not os.path.lexists(output), "Choose a new Windows OpenJDK source bundle path")
    files = {path: git("show", revision + ":" + path) for path in (RECIPE, WORKFLOW, PATCH)}
    if STAGE.encode("ascii") in files[WORKFLOW]:
        files[STAGE] = git("show", revision + ":" + STAGE)
    recipe = files[RECIPE].decode("utf-8")
    base = pin(recipe, "source_commit", 40)
    archive_digest = "sha256:" + pin(recipe, "source_sha256", 64)
    patch_digest = "sha256:" + pin(recipe, "patch_sha256", 64)
    require(sha_bytes(files[PATCH]) == patch_digest, "The committed OpenJDK patch differs from the Windows recipe pin")
    patch_identity = re.match(rb"From ([0-9a-f]{40}) ", files[PATCH])
    require(patch_identity is not None, "The committed OpenJDK patch has no upstream commit identity")

    with tempfile.TemporaryDirectory(prefix=".gridgrind-openjdk-source-", dir=output.parent) as scratch:
        # Stage the archive so the same checked bytes supply both the notices and the bundle.
        staged = Path(scratch) / UPSTREAM
        shutil.copyfile(archive, staged)
        require(sha_file(staged) == archive_digest, "The OpenJDK archive SHA-256 differs from the Windows recipe pin")
        files.update(openjdk_notices(staged, base))
        files["provenance.json"] = (
            canonical(
                {
                    "gridgrindCommit": revision,
                    "openjdkCommit": base,
                    "openjdkArchiveSha256": archive_digest,
                    "openjdkPatchCommit": patch_identity[1].decode("ascii"),
                    "openjdkPatchSha256": patch_digest,
                    "runtimeSource": f".:git:{base}+",
                }
            )
            + b"\n"
        )
        checksums = {UPSTREAM: archive_digest, **{name: sha_bytes(data) for name, data in files.items()}}
        files["SHA256SUMS"] = "".join(
            f"{digest.removeprefix('sha256:')}  {name}\n" for name, digest in sorted(checksums.items())
        ).encode("ascii")

        finished = Path(scratch) / "bundle.tar"
        with tarfile.open(finished, mode="w", format=tarfile.USTAR_FORMAT) as destination, staged.open("rb") as stream:
            add_member(destination, UPSTREAM, stream, staged.stat().st_size)
            for name, data in sorted(files.items()):
                add_member(destination, name, io.BytesIO(data), len(data))
        digest = sha_file(finished)
        os.link(finished, output)
    return digest


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--revision", required=True, help="Full GridGrind commit that built the Windows runtime")
    parser.add_argument(
        "--openjdk-archive", required=True, type=Path, help="Exact upstream tar.gz from the source build recipe"
    )
    parser.add_argument("--output", required=True, type=Path, help="New tar file in an existing output directory")
    args = parser.parse_args()
    try:
        print(f"{bundle(args.revision, args.openjdk_archive, args.output)}  {args.output}")
    except (CandidateError, OSError, UnicodeError, subprocess.SubprocessError, tarfile.TarError) as error:
        parser.exit(1, f"Windows OpenJDK corresponding source failed: {error}\n")


if __name__ == "__main__":
    main()
