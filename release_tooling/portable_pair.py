"""Measure a portable package and its matching installer from trusted inputs."""

import argparse

from release_tooling import portable_linux as linux
from release_tooling import portable_macos as macos
from release_tooling import portable_windows as windows
from release_tooling.portable_archive import MAX_BYTES, check_file, freeze_input, require, retained_legal
from release_tooling.portable_targets import TARGETS, asset_names


def verify_pair(target, version, archive, archive_sha, installer, jar, jar_sha, vendor_dir, work):
    archive_name, installer_name = asset_names(version, target)
    require(archive.name == archive_name and installer.name == installer_name, "Unexpected portable asset names")
    require(target in TARGETS, "Unsupported portable package target")
    cell = TARGETS[target]
    if cell.goos == "linux":
        linux.verify_elf(installer, cell.elf_machine)
        facts = linux.package(
            argparse.Namespace(
                action="verify",
                version=version,
                jar=jar,
                jar_sha256=jar_sha,
                vendor_dir=vendor_dir,
                target=target,
                archive=archive,
                archive_sha256=archive_sha,
            ),
            work,
        )
        produced = linux.build_installer(target, facts, work / installer_name)
        require(
            check_file(installer) == produced["sha256"],
            f"Installer differs from the independently verified {target} build for this archive",
        )
        return {**facts, "installer": produced}
    if cell.goos == "windows":
        return windows.verify(target, version, archive, archive_sha, installer, jar, jar_sha, vendor_dir, work)
    macos.require_native_host()
    retained = freeze_input(jar, work / "retained.jar", jar_sha, MAX_BYTES)
    frozen = freeze_input(archive, work / archive_name, archive_sha, MAX_BYTES)
    legal = retained_legal(retained, version, work / "retained-legal")
    runtime, vendor = macos.vendor_inputs(vendor_dir, work)
    manifest, _ = macos.expected_image(runtime, retained, legal, version, jar_sha)
    transported = work / "transported"
    transported.mkdir()
    image = macos.verify_image(frozen, transported, "gridgrind-" + version, manifest)
    receipt = macos.installer_and_receipt(frozen, image, version, jar_sha, vendor, work / "installer")
    require(
        check_file(installer) == receipt["installerSha256"],
        "Portable installer differs from the verified archive and installer build",
    )
    return receipt
