#!/usr/bin/env python3
"""Build or verify an unsealed Linux portable package from the release's retained JAR."""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.parse import quote

from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.installer_build import compile_installer, launcher_bytes
from release_tooling.portable_archive import (
    MAX_BYTES,
    PINS_FILE,
    SHA,
    VERSION,
    digest,
    encoded,
    extract,
    freeze_input,
    inventory,
    make_archive,
    require,
    retained_legal,
)

TARGETS = {
    "linux-x64": ("TEMURIN_LINUX_AMD64_", "x64", "x86_64", 62, "amd64"),
    "linux-arm64": ("TEMURIN_LINUX_ARM64_", "aarch64", "aarch64", 183, "arm64"),
}
SCHEMA = "gridgrind-portable-linux-1"


def verify_elf(path, machine):
    with path.open("rb") as binary:
        header = binary.read(20)
    require(
        len(header) == 20
        and header[:7] == b"\x7fELF\x02\x01\x01"
        and int.from_bytes(header[18:20], "little") == machine,
        f"Wrong Linux architecture or file type: {path.name}",
    )


def vendor_inputs(target, directory, work):
    prefix, publisher_arch, java_arch, machine, _ = TARGETS[target]
    pins = vendor_sources.runtime_pins(PINS_FILE)
    version = pins["TEMURIN_VERSION"]
    name = f"OpenJDK27U-jre_{publisher_arch}_linux_hotspot_{version.replace('+', '_')}.tar.gz"
    base = "https://github.com/adoptium/temurin27-binaries/releases/download/" + quote("jdk-" + version, safe="")
    size = int(pins[prefix + "BYTES"])
    require(0 < size <= MAX_BYTES, "Invalid approved vendor archive size")
    frozen = work / "vendor"
    frozen.mkdir()
    for key, suffix, limit in (("", "", size), ("METADATA_", ".json", 1024**2), ("CHECKSUM_", ".sha256.txt", 1024)):
        require(pins[prefix + key + "URL"] == f"{base}/{name}{suffix}", "Vendor asset URL disagrees with the tuple")
        freeze_input(
            directory / (name + suffix),
            frozen / (name + suffix),
            pins[prefix + key + "SHA256"],
            limit,
            size if not key else None,
        )
    checksum = (frozen / (name + ".sha256.txt")).read_bytes().split()
    require(checksum == [pins[prefix + "SHA256"].encode(), name.encode()], "Vendor checksum disagrees")
    metadata = json.loads((frozen / (name + ".json")).read_bytes())
    require(
        metadata.get("os") == "linux"
        and metadata.get("arch") == publisher_arch
        and metadata.get("binary_type") == "jre",
        "Vendor metadata has the wrong platform or image type",
    )
    vendor_sources.verify_vendor_build_metadata(metadata, pins, pins[prefix + "SHA256"])

    runtime = extract(frozen / name, work, "jdk-" + version + "-jre", legal_aliases=True)
    identity = vendor_sources.release_properties((runtime / "release").read_text())
    expected = {
        "IMPLEMENTOR": "Eclipse Adoptium",
        "IMPLEMENTOR_VERSION": "Temurin-" + version,
        "JAVA_RUNTIME_VERSION": version,
        "OS_NAME": "Linux",
        "OS_ARCH": java_arch,
        "LIBC": "gnu",
        "IMAGE_TYPE": "JRE",
        "BUILD_SOURCE": "git:" + pins["TEMURIN_BUILD_COMMIT"],
    }
    source = identity.get("SOURCE", "").rsplit(":", 1)[-1]
    require(
        all(identity.get(key) == value for key, value in expected.items())
        and re.fullmatch(r"[a-f0-9]{12,40}", source)
        and pins["TEMURIN_SOURCE_COMMIT"].startswith(source),
        "Java runtime does not match the approved platform and source/build tuple",
    )
    for path in ("bin/java", "lib/libjli.so", "lib/server/libjvm.so"):
        verify_elf(runtime / path, machine)
    require(
        (runtime / "NOTICE").is_file() and (runtime / "legal/java.base/LICENSE").is_file(),
        "Missing vendor legal material",
    )
    return runtime, {
        "version": version,
        "archive": name,
        "archiveBytes": size,
        "archiveSha256": pins[prefix + "SHA256"],
        "metadataSha256": pins[prefix + "METADATA_SHA256"],
        "checksumSha256": pins[prefix + "CHECKSUM_SHA256"],
        "source": {
            "url": pins["TEMURIN_SOURCE_URL"],
            "sha256": pins["TEMURIN_SOURCE_SHA256"],
            "commit": pins["TEMURIN_SOURCE_COMMIT"],
        },
        "build": {
            "url": pins["TEMURIN_BUILD_URL"],
            "sha256": pins["TEMURIN_BUILD_SHA256"],
            "commit": pins["TEMURIN_BUILD_COMMIT"],
        },
    }


def package(args, work):
    require(
        len(args.version) <= 64 and VERSION.fullmatch(args.version) and SHA.fullmatch(args.jar_sha256),
        "Expected a canonical version and a trusted lowercase JAR SHA-256",
    )
    jar = freeze_input(args.jar, work / "retained.jar", args.jar_sha256, MAX_BYTES)
    legal = retained_legal(jar, args.version, work / "legal")
    runtime, vendor = vendor_inputs(args.target, args.vendor_dir, work)
    name = "gridgrind-" + args.version
    image = work / name
    image.mkdir(mode=0o755)
    image.chmod(0o755)
    runtime.rename(image / "runtime")
    legal.rename(image / "legal")
    for directory in (image / "bin", image / "lib", image / "legal"):
        directory.mkdir(exist_ok=True)
        directory.chmod(0o755)
    for notice in (image / "legal").iterdir():
        notice.chmod(0o644)
    shutil.copyfile(jar, image / "lib/gridgrind.jar")
    (image / "lib/gridgrind.jar").chmod(0o644)
    launcher = image / "bin/gridgrind"
    launcher.write_bytes(launcher_bytes("runtime/bin/java"))
    launcher.chmod(0o755)
    manifest = {
        "schema": SCHEMA,
        "target": args.target,
        "version": args.version,
        "jarSha256": args.jar_sha256,
        "runtime": vendor,
        "entries": inventory(image),
    }
    (image / "manifest").write_bytes(encoded(manifest))
    (image / "manifest").chmod(0o644)

    archive_name = f"{name}-{args.target}.tar.gz"
    require(args.archive.name == archive_name, f"Expected archive name {archive_name}")
    if args.action == "build":
        built = work / archive_name
        make_archive(image, built)
    else:
        require(
            args.archive_sha256 and SHA.fullmatch(args.archive_sha256),
            "Verification requires a trusted archive SHA-256",
        )
        built = freeze_input(args.archive, work / archive_name, args.archive_sha256, MAX_BYTES)
    transported = work / "transported"
    transported.mkdir()
    unpacked = extract(built, transported, name)
    require(inventory(unpacked) == inventory(image), "Portable package differs from the verified inventory")
    if args.action == "build":
        # The checked file becomes visible in one step and never replaces an existing output.
        os.link(built, args.archive)
    return {
        "archive": archive_name,
        "archiveBytes": built.stat().st_size,
        "archiveSha256": digest(built),
        "manifestSha256": digest(image / "manifest"),
        "jarSha256": args.jar_sha256,
        "runtime": vendor,
        "target": args.target,
        "version": args.version,
    }


def build_installer(target, facts, output):
    name = f"install-gridgrind-{target}"
    require(output.name == name and not os.path.lexists(output), f"Choose a new installer path named {name}")
    machine = TARGETS[target][3]
    with tempfile.TemporaryDirectory(prefix=".gridgrind-helper-", dir=output.parent) as scratch:
        candidate = Path(scratch) / name
        compile_installer(target, facts, candidate)
        verify_elf(candidate, machine)
        os.link(candidate, output)
    return {"name": name, "bytes": output.stat().st_size, "sha256": digest(output)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=("build", "verify", "installer"))
    parser.add_argument("--target", choices=TARGETS, required=True)
    parser.add_argument("--version", required=True)
    parser.add_argument("--jar", type=Path, required=True)
    parser.add_argument("--jar-sha256", required=True)
    parser.add_argument("--vendor-dir", type=Path, required=True)
    parser.add_argument("--archive", type=Path, required=True)
    parser.add_argument("--archive-sha256")
    parser.add_argument("--installer", type=Path)
    args = parser.parse_args()
    if args.action == "build" and (args.archive_sha256 or os.path.lexists(args.archive)):
        parser.error("Build requires a new output archive and no archive SHA-256")
    if (args.action == "installer") != bool(args.installer):
        parser.error("Installer mode requires --installer")
    try:
        # Keep construction on the output filesystem so publication cannot degrade to a copy.
        with tempfile.TemporaryDirectory(prefix=".gridgrind-portable-", dir=args.archive.parent) as scratch:
            facts = package(args, Path(scratch))
        if args.action == "installer":
            facts["installer"] = build_installer(args.target, facts, args.installer)
        sys.stdout.buffer.write(encoded(facts))
    except (OSError, KeyError, ValueError, subprocess.SubprocessError) as error:
        parser.exit(1, f"Linux portable package failed: {error}\n")


if __name__ == "__main__":
    main()
