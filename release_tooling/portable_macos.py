#!/usr/bin/env python3
"""Assemble or verify an isolated Apple Silicon portable candidate from retained inputs."""

import argparse
import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import quote

from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.installer_build import compile_installer, launcher_bytes
from release_tooling.portable_archive import (
    MAX_BYTES,
    SHA,
    VERSION,
    check_file,
    digest,
    encoded,
    extract,
    freeze_input,
    inventory,
    make_archive,
    require,
    retained_legal,
)
from release_tooling.portable_targets import TARGETS, asset_names, installer_name

SCHEMA = "gridgrind-portable-macos-arm64-1"
TARGET = "macos-arm64"
INSTALLER = installer_name(TARGET)
RECEIPT = "portable-candidate.json"


def vendor_inputs(directory, destination):
    cell = TARGETS[TARGET]
    pins = vendor_sources.runtime_pins(cell.runtime_pins)
    version = pins["TEMURIN_VERSION"]
    filename = f"OpenJDK27U-jre_{cell.vendor_arch}_mac_hotspot_{version.replace('+', '_')}.tar.gz"
    url = (
        "https://github.com/adoptium/temurin27-binaries/releases/download/"
        f"{quote('jdk-' + version, safe='')}/{filename}"
    )
    prefix = cell.runtime_pin_prefix
    inputs = destination / "vendor-inputs"
    inputs.mkdir()
    size = int(pins[prefix + "BYTES"])
    require(0 < size <= MAX_BYTES, "Invalid approved vendor archive size")
    for key, suffix, limit in (("", "", size), ("METADATA_", ".json", 1024 * 1024), ("CHECKSUM_", ".sha256.txt", 1024)):
        require(pins[prefix + key + "URL"] == url + suffix, "macOS JRE URL disagrees with the approved tuple")
        freeze_input(
            directory / (filename + suffix),
            inputs / (filename + suffix),
            pins[prefix + key + "SHA256"],
            limit,
            size if not key else None,
        )
    checksum = (inputs / (filename + ".sha256.txt")).read_bytes().split()
    require(checksum == [pins[prefix + "SHA256"].encode(), filename.encode()], "Vendor checksum disagrees")
    metadata = json.loads((inputs / (filename + ".json")).read_bytes())
    require(
        metadata.get("os") == "mac"
        and metadata.get("arch") == cell.vendor_arch
        and metadata.get("binary_type") == "jre",
        "Vendor metadata has the wrong platform or image type",
    )
    vendor_sources.verify_vendor_build_metadata(metadata, pins, pins[prefix + "SHA256"])
    jre = extract(inputs / filename, destination, "jdk-" + version + "-jre", vendor=True)
    home = jre / "Contents/Home"
    identity = vendor_sources.release_properties((home / "release").read_text())
    expected = {
        "IMPLEMENTOR": "Eclipse Adoptium",
        "IMPLEMENTOR_VERSION": "Temurin-" + version,
        "JAVA_RUNTIME_VERSION": version,
        "OS_NAME": "Darwin",
        "OS_ARCH": cell.java_arch,
        "IMAGE_TYPE": "JRE",
        "BUILD_SOURCE": "git:" + pins["TEMURIN_BUILD_COMMIT"],
    }
    source = identity.get("SOURCE", "").rsplit(":", 1)[-1]
    require(
        all(identity.get(key) == value for key, value in expected.items())
        and re.fullmatch(r"[a-f0-9]{12,40}", source)
        and pins["TEMURIN_SOURCE_COMMIT"].startswith(source),
        "Java bundle does not match the approved platform and source/build tuple",
    )
    verify_signature(jre)
    return jre, {
        "version": version,
        "archiveSha256": pins[prefix + "SHA256"],
        "metadataSha256": pins[prefix + "METADATA_SHA256"],
        "checksumSha256": pins[prefix + "CHECKSUM_SHA256"],
        "sourceCommit": pins["TEMURIN_SOURCE_COMMIT"],
        "buildCommit": pins["TEMURIN_BUILD_COMMIT"],
    }


def verify_signature(bundle):
    require(
        all(
            (bundle / path).is_file()
            for path in (
                "Contents/Info.plist",
                "Contents/_CodeSignature/CodeResources",
                "Contents/Home/bin/java",
                "Contents/Home/NOTICE",
            )
        )
        and (bundle / "Contents/Home/legal").is_dir(),
        "Vendor bundle, signature material or notices are missing",
    )
    java = bundle / "Contents/Home/bin/java"
    require(
        subprocess.check_output(["/usr/bin/lipo", "-archs", java], text=True, timeout=30).strip() == "arm64",
        "Bundled Java is not Apple Silicon",
    )
    subprocess.run(["/usr/bin/codesign", "--verify", "--deep", "--strict", bundle], check=True, timeout=60)


def expected_image(jre, jar, legal, version, jar_sha):
    records = {name: ["d", 0o755] for name in ("bin", "lib", "legal", "runtime")}
    records.update({"runtime/" + name: entry for name, entry in inventory(jre).items()})
    files = {"lib/gridgrind.jar": (jar, 0o644)}
    files.update({"legal/" + path.name: (path, 0o644) for path in legal.iterdir()})
    records.update({name: ["f", mode, source.stat().st_size, digest(source)] for name, (source, mode) in files.items()})
    launcher = launcher_bytes("runtime/Contents/Home/bin/java")
    records["bin/gridgrind"] = ["f", 0o755, len(launcher), hashlib.sha256(launcher).hexdigest()]
    return {"schema": SCHEMA, "version": version, "jarSha256": jar_sha, "entries": records}, files


def package_facts(archive, extracted, version, jar_sha):
    return {
        "schema": SCHEMA,
        "version": version,
        "archiveBytes": archive.stat().st_size,
        "archiveSha256": digest(archive),
        "jarSha256": jar_sha,
        "manifestSha256": digest(extracted / "manifest"),
    }


def verify_image(archive, destination, root, manifest):
    image = extract(archive, destination, root)
    header = image / "manifest"
    require(header.is_file() and header.read_bytes() == encoded(manifest), "Portable manifest does not match")
    actual = inventory(image)
    require(
        actual.pop("manifest")[:2] == ["f", 0o644] and actual == manifest["entries"],
        "Portable inventory does not match",
    )
    verify_signature(image / "runtime")
    return image


def installer_and_receipt(archive, image, version, jar_sha, runtime, output):
    facts = package_facts(archive, image, version, jar_sha)
    compile_installer(TARGET, facts, output)
    return {
        "package": facts,
        "archive": archive.name,
        "installer": INSTALLER,
        "installerSha256": digest(output),
        "runtime": runtime,
    }


def require_native_host():
    require(
        platform.system() == "Darwin"
        and platform.machine() == TARGETS[TARGET].uname_machine
        and subprocess.check_output(["/usr/sbin/sysctl", "-n", "sysctl.proc_translated"]).strip() == b"0",
        "Portable candidates require native Apple Silicon macOS",
    )


def candidate(args):
    require_native_host()
    require(
        len(args.version) <= 64 and VERSION.fullmatch(args.version) and SHA.fullmatch(args.jar_sha256),
        "Use a canonical release version and a trusted lowercase JAR SHA-256",
    )
    if args.action == "verify":
        require(
            args.receipt_sha256 and SHA.fullmatch(args.receipt_sha256),
            "Verification requires the trusted candidate receipt SHA-256",
        )
        receipt_path = args.output / RECEIPT
        check_file(receipt_path, args.receipt_sha256)
        require(receipt_path.stat().st_size <= 16 * 1024, "Invalid candidate receipt size")
        confirmed = json.loads(receipt_path.read_bytes())
        require(
            confirmed["archive"] == asset_names(args.version, TARGET)[0]
            and confirmed["installer"] == INSTALLER
            and confirmed["package"]["jarSha256"] == args.jar_sha256,
            "Candidate receipt differs from the requested version and retained JAR",
        )
        check_file(
            args.output / confirmed["archive"],
            confirmed["package"]["archiveSha256"],
            confirmed["package"]["archiveBytes"],
        )
        check_file(args.output / INSTALLER, confirmed["installerSha256"])
    else:
        require(args.receipt_sha256 is None, "A candidate has no receipt until it has been built")
    root = "gridgrind-" + args.version
    archive_name, _ = asset_names(args.version, TARGET)
    if args.action == "build":
        require(not os.path.lexists(args.output), "Choose a new candidate output directory")
    args.output = args.output.resolve()
    with tempfile.TemporaryDirectory(prefix="gridgrind-portable-") as scratch:
        scratch = Path(scratch)
        jar_sha = args.jar_sha256
        jar = freeze_input(args.jar, scratch / "retained.jar", jar_sha, MAX_BYTES)
        legal = retained_legal(jar, args.version, scratch / "retained-legal")
        jre, runtime = vendor_inputs(args.vendor_dir, scratch)
        manifest, files = expected_image(jre, jar, legal, args.version, jar_sha)
        bundle = args.output
        if args.action == "build":
            image = scratch / root
            image.mkdir(mode=0o755)
            image.chmod(0o755)
            jre.rename(image / "runtime")
            for name in ("bin", "legal", "lib"):
                (image / name).mkdir()
                (image / name).chmod(0o755)
            for name, (source, mode) in files.items():
                shutil.copyfile(source, image / name)
                (image / name).chmod(mode)
            launcher = image / "bin/gridgrind"
            launcher.write_bytes(launcher_bytes("runtime/Contents/Home/bin/java"))
            launcher.chmod(0o755)
            (image / "manifest").write_bytes(encoded(manifest))
            (image / "manifest").chmod(0o644)
            bundle = scratch / "candidate"
            bundle.mkdir()
            make_archive(image, bundle / archive_name)
        archive = bundle / archive_name
        check_file(archive)
        transported = scratch / "transported"
        transported.mkdir()
        image = verify_image(archive, transported, root, manifest)
        installer = scratch / INSTALLER
        receipt_record = installer_and_receipt(archive, image, args.version, jar_sha, runtime, installer)
        receipt = encoded(receipt_record)
        if args.action == "build":
            installer.rename(bundle / INSTALLER)
            (bundle / RECEIPT).write_bytes(receipt)
            with tempfile.TemporaryDirectory(prefix=".gridgrind-output-", dir=args.output.parent) as output_stage:
                staged = Path(output_stage) / "candidate"
                shutil.copytree(bundle, staged)
                require(not os.path.lexists(args.output), "Candidate output path became occupied")
                staged.rename(args.output)
        else:
            require(
                check_file(bundle / INSTALLER) == digest(installer),
                "Portable installer differs from the verified archive and installer build",
            )
            require(
                check_file(bundle / RECEIPT) == hashlib.sha256(receipt).hexdigest(),
                "Portable candidate receipt differs from the verified release inputs",
            )
    return receipt


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=("build", "verify"))
    parser.add_argument("--version", required=True)
    parser.add_argument("--jar", required=True, type=Path)
    parser.add_argument("--jar-sha256", required=True)
    parser.add_argument("--receipt-sha256", help="Trusted candidate receipt SHA-256 for verify")
    parser.add_argument("--vendor-dir", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    try:
        sys.stdout.buffer.write(candidate(parser.parse_args()))
    except (
        OSError,
        ValueError,
        EOFError,
        KeyError,
        TypeError,
        tarfile.TarError,
        zipfile.BadZipFile,
        subprocess.SubprocessError,
    ) as error:
        parser.exit(1, f"{error}\n")


if __name__ == "__main__":
    main()
