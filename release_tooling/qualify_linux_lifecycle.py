#!/usr/bin/env python3
"""Rehearse an exact Linux portable installation on native ext4 without networking."""

import argparse
import subprocess
from pathlib import Path

from release_tooling.portable_archive import MAX_BYTES, ROOT, VERSION
from release_tooling.portable_linux import TARGETS as LINUX_PACKAGES
from release_tooling.portable_linux import verify_elf
from release_tooling.portable_targets import TARGETS, asset_names
from release_tooling.qualify_linux_workbooks import PLATFORMS, docker, text
from release_tooling.release_candidate import (
    digest,
    exact,
    identity,
    read_json,
    require,
    sha_bytes,
    sha_file,
    write_json,
)
from release_tooling.release_targets import reference, verify_asset, verify_host


def checked_asset(path, expected):
    require(
        path.is_file() and not path.is_symlink() and 0 < path.stat().st_size <= MAX_BYTES,
        f"Missing or oversized asset: {path.name}",
    )
    require(sha_file(path) == digest(expected), f"Asset differs from trusted bytes: {path.name}")
    return {"path": path.name, "size": path.stat().st_size, "sha256": expected}


def rehearsal_input(args):
    if args.stage is not None:
        require(args.version is None, "A retained JAR stage supplies its own release version")
        staged = read_json(args.stage / "retained-jar.json", 16384)
        exact(staged, ("formatVersion", "identity", "jar", "linuxStage", "linuxManifestSha256"))
        require(
            type(staged["formatVersion"]) is int and staged["formatVersion"] == 2,
            "Unsupported retained JAR stage format",
        )
        ident = identity(staged["identity"])
        reference(staged["linuxStage"])
        digest(staged["linuxManifestSha256"])
        jar = verify_asset(staged["jar"], args.stage, "gridgrind.jar")
        require(staged["jar"]["sha256"] == digest(args.jar_sha256), "Retained JAR differs from the trusted digest")
        return (
            jar,
            ident["version"],
            {key: staged[key] for key in ("identity", "linuxStage", "linuxManifestSha256", "jar")},
        )
    require(
        args.version is not None and len(args.version) <= 64 and VERSION.fullmatch(args.version),
        "A checkout rehearsal needs its measured JAR version",
    )
    return (
        args.jar,
        args.version,
        {"checkoutRehearsal": True, "version": args.version, "jar": checked_asset(args.jar, args.jar_sha256)},
    )


def run(args):
    jar, version, measured_input = rehearsal_input(args)
    archive_name, helper_name = asset_names(version, args.target)
    archive, helper = args.assets / archive_name, args.assets / helper_name
    archive_record = checked_asset(archive, args.archive_sha256)
    helper_record = checked_asset(helper, args.installer_sha256)

    platform, machine = PLATFORMS[args.target]
    machine_name = TARGETS[args.target].machine
    verify_elf(helper, LINUX_PACKAGES[args.target][3])
    require(
        text("info", "--format", "{{.Architecture}}") == machine,
        "This rehearsal requires a matching native Docker host",
    )
    image = text("image", "inspect", "--format", "{{.Id}}", args.image)
    require(
        text("image", "inspect", "--format", "{{.Os}}/{{.Architecture}}", image) == platform,
        "The preloaded stock Ubuntu image must match the target architecture",
    )

    args.output.mkdir(mode=0o700)
    container = text(
        "run",
        "-d",
        "--rm",
        "--pull=never",
        "--platform",
        platform,
        "--network",
        "none",
        "--user",
        "0:0",
        "--entrypoint",
        "/bin/sleep",
        "--mount",
        "type=volume,destination=/native",
        image,
        "900",
    )
    try:
        require(text("exec", container, "uname", "-m") == machine, "The guest has the wrong machine architecture")
        filesystem = text("exec", container, "findmnt", "-no", "FSTYPE", "-T", "/native")
        require(filesystem == "ext4", f"The native Docker volume requires ext4, found {filesystem!r}")
        host = {
            "system": text("exec", container, "sh", "-ec", '. /etc/os-release; printf %s "$NAME"'),
            "release": text("exec", container, "sh", "-ec", '. /etc/os-release; printf %s "$VERSION_ID"'),
            "build": text("exec", container, "uname", "-r"),
            "machine": machine_name,
            "process": machine_name,
            "filesystem": filesystem,
            "native": True,
        }
        verify_host(args.target, host)
        libc = text("exec", container, "getconf", "GNU_LIBC_VERSION")
        require(libc.startswith("glibc "), "The native guest requires glibc")
        docker(
            "exec",
            container,
            "sh",
            "-ec",
            "mkdir /native/assets; mkdir -m 700 /native/home /native/workspace; "
            "chown 65534:65534 /native/home /native/workspace",
        )
        for path, name, expected in (
            (jar, "reference.jar", args.jar_sha256),
            (archive, archive_name, args.archive_sha256),
            (helper, helper_name, args.installer_sha256),
        ):
            dest = "/native/assets/" + name
            docker("cp", path, f"{container}:{dest}")
            require(
                "sha256:" + text("exec", container, "sha256sum", dest).split()[0] == expected,
                f"Staged guest asset differs: {name}",
            )
        docker("exec", container, "chmod", "755", "/native/assets/" + helper_name)
        fixture = ROOT / "scripts/fixtures/linux_lifecycle.sh"
        docker("cp", fixture, f"{container}:/native/rehearse.sh")
        # The rehearsal account can remove the archive after the final installation.
        docker("exec", container, "chown", "65534:65534", "/native/assets")

        try:
            result = docker(
                "exec",
                "--user",
                "65534:65534",
                "--env",
                "HOME=/native/home",
                "--env",
                "LC_ALL=C.UTF-8",
                container,
                "sh",
                "/native/rehearse.sh",
                archive_name,
                helper_name,
                version,
                machine,
                args.jar_sha256[7:],
                check=False,
            )
        except subprocess.TimeoutExpired as error:
            (args.output / "stdout.log").write_bytes(error.stdout or b"")
            (args.output / "stderr.log").write_bytes(error.stderr or b"")
            raise ValueError(f"Native lifecycle rehearsal timed out. See {args.output}") from error
        (args.output / "stdout.log").write_bytes(result.stdout)
        (args.output / "stderr.log").write_bytes(result.stderr)
        write_json(
            args.output / "linux-lifecycle-rehearsal.json",
            {
                **measured_input,
                "target": args.target,
                "host": host,
                "libc": libc,
                "image": image,
                "network": "none",
                "archive": archive_record,
                "installer": helper_record,
                "exit": result.returncode,
                "stdoutSha256": sha_bytes(result.stdout),
                "stderrSha256": sha_bytes(result.stderr),
            },
        )
        require(result.returncode == 0, f"Native lifecycle rehearsal failed. See {args.output}")
    finally:
        docker("stop", container, check=False)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--target", choices=PLATFORMS, required=True)
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--stage", type=Path, help="Downloaded retained JAR role directory")
    source.add_argument("--jar", type=Path, help="Measured checkout JAR. Does not provide a release identity.")
    parser.add_argument("--version", help="Version for a checkout rehearsal")
    parser.add_argument("--assets", type=Path, required=True, help="Directory with the sealed Linux archive and helper")
    parser.add_argument("--jar-sha256", required=True, help="Trusted sha256: digest of the retained JAR")
    parser.add_argument("--archive-sha256", required=True, help="Trusted sha256: digest of the Linux archive")
    parser.add_argument("--installer-sha256", required=True, help="Trusted sha256: digest of the Linux helper")
    parser.add_argument("--image", required=True, help="Preloaded stock Ubuntu 26.04 image for the native target")
    parser.add_argument("--output", type=Path, required=True, help="New rehearsal evidence directory")
    args = parser.parse_args()
    try:
        run(args)
    except (OSError, KeyError, ValueError, subprocess.SubprocessError) as error:
        parser.exit(1, f"Linux lifecycle rehearsal failed: {error}\n")


if __name__ == "__main__":
    main()
