#!/usr/bin/env python3
"""Propose a coordinated Temurin pin update after checking publisher and image metadata."""

import argparse
import difflib
import hashlib
import json
import re
import subprocess
import sys
from pathlib import Path
from urllib.parse import quote
from urllib.request import urlopen

from release_tooling import prepare_container_sources as vendor_sources

ROOT = Path(__file__).resolve().parents[1]
PINS_FILE = "release/container-runtime.properties"
ARCHITECTURES = {"amd64": "x64", "arm64": "aarch64"}
CHECKSUM = r"[a-f0-9]{64}"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def command(*args):
    return subprocess.check_output(args, text=True, timeout=300)


def checksum(url):
    digest = hashlib.sha256()
    with urlopen(url, timeout=30) as response:
        for chunk in iter(lambda: response.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def candidate(version, tag):
    require(
        re.fullmatch(r"27(?:\.\d+){1,4}\+\d+", version),
        "Expected a stable Java 27 binary version including its build number",
    )
    require(
        re.fullmatch(r"27(?:\.\d+){1,4}(?:_\d+)?-jdk-resolute", tag),
        "Expected a versioned Temurin 27 JDK tag for Ubuntu Resolute",
    )
    release = "jdk-" + version
    project = "adoptium/temurin27-binaries"
    release_tag = quote(release, safe="")
    manifest = json.loads(
        command("docker", "buildx", "imagetools", "inspect", "eclipse-temurin:" + tag, "--format", "{{json .Manifest}}")
    )
    digest = manifest.get("digest") or ""
    require(re.fullmatch("sha256:" + CHECKSUM, digest), "Expected an immutable manifest digest")
    platforms = {
        (entry["platform"].get("os"), entry["platform"].get("architecture")) for entry in manifest["manifests"]
    }
    require(
        all(("linux", arch) in platforms for arch in ARCHITECTURES),
        "Image must publish both supported Linux architectures",
    )
    image = f"eclipse-temurin:{tag}@{digest}"
    identities = {
        arch: vendor_sources.release_properties(
            command(
                "docker",
                "run",
                "--rm",
                "--network",
                "none",
                "--platform",
                "linux/" + arch,
                "--entrypoint",
                "cat",
                image,
                "/opt/java/openjdk/release",
            )
        )
        for arch in ARCHITECTURES
    }
    for identity in identities.values():
        require(
            identity.get("IMPLEMENTOR") == "Eclipse Adoptium"
            and identity.get("JAVA_RUNTIME_VERSION") == version
            and identity.get("IMPLEMENTOR_VERSION") == "Temurin-" + version,
            "The selected image and vendor binary version differ",
        )

    publication = json.loads(command("gh", "api", f"repos/{project}/releases/tags/{release_tag}"))
    require(
        publication["tag_name"] == release and not publication["prerelease"] and not publication["draft"],
        "Expected the publisher's stable release",
    )
    assets = {asset["name"]: asset for asset in publication["assets"]}
    suffix = version.replace("+", "_")

    def asset(key, name):
        item = assets[name]
        url = f"https://github.com/{project}/releases/download/{release_tag}/{name}"
        require(item["browser_download_url"] == url, f"Unexpected download URL for {name}")
        digest = item.get("digest") or ""
        require(re.fullmatch("sha256:" + CHECKSUM, digest), f"No publisher digest for {name}")
        return {key + "_URL": url, key + "_SHA256": digest.removeprefix("sha256:")}

    pins = {"JAVA_BASE_IMAGE": image, "TEMURIN_VERSION": version, "TEMURIN_SCM_REF": release + "_adopt"}
    pins.update(asset("TEMURIN_SOURCE", f"OpenJDK27U-jdk-sources_{suffix}.tar.gz"))
    metadata = {}
    for arch, vendor_arch in ARCHITECTURES.items():
        key = "TEMURIN_" + arch.upper()
        filename = f"OpenJDK27U-jdk_{vendor_arch}_linux_hotspot_{suffix}.tar.gz"
        pins.update(asset(key, filename))
        pins.update(asset(key + "_METADATA", filename + ".json"))
        with urlopen(pins[key + "_METADATA_URL"], timeout=30) as response:
            data = response.read(1024 * 1024)
        require(
            hashlib.sha256(data).hexdigest() == pins[key + "_METADATA_SHA256"],
            f"Publisher metadata checksum mismatch for {arch}",
        )
        metadata[arch] = json.loads(data)
    for pin, field, prefix in [
        ("TEMURIN_SOURCE_COMMIT", "openjdk_source", "https://github.com/adoptium/jdk27u/commit/"),
        ("TEMURIN_BUILD_COMMIT", "buildRef", "https://github.com/adoptium/temurin-build/commit/"),
    ]:
        commit = metadata["amd64"][field].removeprefix(prefix)
        require(re.fullmatch(r"[a-f0-9]{40}", commit), f"Invalid publisher identity for {pin}")
        pins[pin] = commit
    for arch, identity in identities.items():
        vendor_sources.verify_vendor_metadata(metadata[arch], pins, arch)
        source = identity.get("SOURCE", "").rsplit(":", 1)[-1]
        require(
            re.fullmatch(r"[a-f0-9]{12,40}", source)
            and pins["TEMURIN_SOURCE_COMMIT"].startswith(source)
            and identity.get("BUILD_SOURCE") == "git:" + pins["TEMURIN_BUILD_COMMIT"],
            f"The {arch} image does not match the binary's source and build commits",
        )
    for arch, vendor_arch in ARCHITECTURES.items():
        key = "TEMURIN_LINUX_" + arch.upper()
        name = f"OpenJDK27U-jre_{vendor_arch}_linux_hotspot_{suffix}.tar.gz"
        pins.update(asset(key, name))
        pins.update(asset(key + "_METADATA", name + ".json"))
        pins.update(asset(key + "_CHECKSUM", name + ".sha256.txt"))
        size = assets[name]["size"]
        require(type(size) is int and 0 < size <= 1024**3, "Invalid Linux JRE size")
        pins[key + "_BYTES"] = str(size)
        with urlopen(pins[key + "_METADATA_URL"], timeout=30) as response:
            data = response.read(1024**2 + 1)
        require(
            len(data) <= 1024**2 and hashlib.sha256(data).hexdigest() == pins[key + "_METADATA_SHA256"],
            f"Publisher JRE metadata differs for {arch}",
        )
        jre = json.loads(data)
        require(
            jre.get("os") == "linux" and jre.get("arch") == vendor_arch and jre.get("binary_type") == "jre",
            f"Unexpected Linux JRE platform for {arch}",
        )
        vendor_sources.verify_vendor_build_metadata(jre, pins, pins[key + "_SHA256"])
        with urlopen(pins[key + "_CHECKSUM_URL"], timeout=30) as response:
            data = response.read(1025)
        require(
            len(data) <= 1024
            and hashlib.sha256(data).hexdigest() == pins[key + "_CHECKSUM_SHA256"]
            and data.split() == [pins[key + "_SHA256"].encode(), name.encode()],
            f"Linux JRE checksum differs for {arch}",
        )
    mac_key = "TEMURIN_MAC_ARM64"
    mac_name = f"OpenJDK27U-jre_aarch64_mac_hotspot_{suffix}.tar.gz"
    pins.update(asset(mac_key, mac_name))
    pins.update(asset(mac_key + "_METADATA", mac_name + ".json"))
    pins.update(asset(mac_key + "_CHECKSUM", mac_name + ".sha256.txt"))
    mac_size = assets[mac_name]["size"]
    require(isinstance(mac_size, int) and 0 < mac_size <= 1024**3, "Invalid macOS archive size")
    pins[mac_key + "_BYTES"] = str(mac_size)
    with urlopen(pins[mac_key + "_METADATA_URL"], timeout=30) as response:
        data = response.read(1024 * 1024)
    require(
        hashlib.sha256(data).hexdigest() == pins[mac_key + "_METADATA_SHA256"],
        "Publisher metadata checksum mismatch for macOS ARM64",
    )
    mac_metadata = json.loads(data)
    require(
        mac_metadata.get("os") == "mac"
        and mac_metadata.get("arch") == "aarch64"
        and mac_metadata.get("binary_type") == "jre",
        "Unexpected macOS runtime platform",
    )
    vendor_sources.verify_vendor_build_metadata(mac_metadata, pins, pins[mac_key + "_SHA256"])
    with urlopen(pins[mac_key + "_CHECKSUM_URL"], timeout=30) as response:
        checksum_bytes = response.read(1024)
    require(
        hashlib.sha256(checksum_bytes).hexdigest() == pins[mac_key + "_CHECKSUM_SHA256"]
        and checksum_bytes.split() == [pins[mac_key + "_SHA256"].encode(), mac_name.encode()],
        "macOS archive checksum asset differs from the release digest",
    )
    mac_jdk_key = mac_key + "_JDK"
    mac_jdk_name = f"OpenJDK27U-jdk_aarch64_mac_hotspot_{suffix}.tar.gz"
    pins.update(asset(mac_jdk_key, mac_jdk_name))
    pins.update(asset(mac_jdk_key + "_METADATA", mac_jdk_name + ".json"))
    with urlopen(pins[mac_jdk_key + "_METADATA_URL"], timeout=30) as response:
        data = response.read(1024 * 1024)
    require(
        hashlib.sha256(data).hexdigest() == pins[mac_jdk_key + "_METADATA_SHA256"],
        "Publisher metadata checksum mismatch for the macOS qualification JDK",
    )
    mac_jdk_metadata = json.loads(data)
    require(
        mac_jdk_metadata.get("os") == "mac"
        and mac_jdk_metadata.get("arch") == "aarch64"
        and mac_jdk_metadata.get("binary_type") == "jdk",
        "Unexpected macOS qualification JDK platform",
    )
    vendor_sources.verify_vendor_build_metadata(mac_jdk_metadata, pins, pins[mac_jdk_key + "_SHA256"])
    pins["TEMURIN_BUILD_URL"] = (
        "https://codeload.github.com/adoptium/temurin-build/tar.gz/" + pins["TEMURIN_BUILD_COMMIT"]
    )
    pins["TEMURIN_BUILD_SHA256"] = checksum(pins["TEMURIN_BUILD_URL"])
    return pins


def patch(root, pins):
    current = vendor_sources.runtime_pins(root / PINS_FILE)
    require(pins.keys() <= current.keys(), "Unknown runtime pin")
    old_image = current["JAVA_BASE_IMAGE"]
    new_image = pins["JAVA_BASE_IMAGE"]
    old_base = old_image.split("@")[0]
    new_base = new_image.split("@")[0]
    old = (root / "Dockerfile").read_text()
    old_from = f"FROM {old_image} AS java-base\n"
    old_label = f'LABEL org.opencontainers.image.base.name="docker.io/library/{old_base}"\n'
    require(
        old.count(old_from) == old.count(old_label) == 1,
        "Dockerfile base or label does not match the current runtime pin",
    )
    updated = old.replace(old_from, f"FROM {new_image} AS java-base\n").replace(
        old_label, f'LABEL org.opencontainers.image.base.name="docker.io/library/{new_base}"\n'
    )
    properties = (root / PINS_FILE).read_text()
    lines = properties.splitlines(keepends=True)
    for index, line in enumerate(lines):
        key = line.partition("=")[0]
        if key in pins:
            lines[index] = f"{key}={pins[key]}\n"
    for path, before, after in [("Dockerfile", old, updated), (PINS_FILE, properties, "".join(lines))]:
        yield from difflib.unified_diff(
            before.splitlines(keepends=True), after.splitlines(keepends=True), "a/" + path, "b/" + path
        )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("version", help="Adoptium binary version, including +build")
    parser.add_argument("image_tag", help="Docker Hub's exact Temurin JDK tag")
    args = parser.parse_args()
    try:
        # Validate both inputs and both files before emitting any patch text.
        sys.stdout.writelines(list(patch(ROOT, candidate(args.version, args.image_tag))))
    except (OSError, KeyError, ValueError, subprocess.SubprocessError) as error:
        parser.exit(1, f"Temurin pin refresh failed: {error}\n")


if __name__ == "__main__":
    main()
