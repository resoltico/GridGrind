"""Verify the vendor JRE and its corresponding source and exclude Microsoft CRT redistributables."""

import os
import re
import shutil
import stat
import struct
import tempfile
import time
import zipfile
from dataclasses import dataclass
from pathlib import Path
from urllib.error import URLError
from urllib.parse import urlsplit

from release_tooling.portable_archive import (
    COMPONENT,
    MAX_BYTES,
    MAX_MEMBERS,
    SHA,
    check_file,
    fetch_pinned_asset,
    freeze_input,
    require,
)
from release_tooling.portable_targets import TARGETS, targets_for
from release_tooling.prepare_container_sources import release_properties, runtime_pins
from release_tooling.windows_redist_preflight import CRT_NAME

VC_DLLS = {"msvcp140.dll", "vcruntime140.dll", "vcruntime140_1.dll"}
DOS_DEVICE = re.compile(r"(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])", re.ASCII | re.IGNORECASE)


@dataclass(frozen=True)
class Asset:
    name: str
    bytes: int
    sha256: str
    url: str


def _assets(target):
    require(target in targets_for("windows"), f"No pinned Liberica runtime for {target}")
    cell = TARGETS[target]
    pins = runtime_pins(cell.runtime_pins)
    version = pins["LIBERICA_VERSION"]
    require(re.fullmatch(r"[0-9]+(?:\.[0-9]+)*\+[0-9]+", version), "Malformed Liberica runtime version")
    runtime_name = f"bellsoft-jre{version}-windows-{cell.vendor_arch}.zip"
    requested = (
        (cell.runtime_pin_prefix, runtime_name),
        ("LIBERICA_SOURCE_", f"bellsoft-jdk{version}-src.tar.gz"),
        (cell.runtime_pin_prefix + "SBOM_", runtime_name + ".json"),
    )
    assets = []
    for prefix, name in requested:
        url = pins[prefix + "URL"]
        size = int(pins[prefix + "BYTES"])
        digest = pins[prefix + "SHA256"]
        parsed = urlsplit(url)
        require(
            parsed.scheme == "https"
            and parsed.netloc == "github.com"
            and parsed.path.rsplit("/", 1)[-1] == name
            and not parsed.query
            and not parsed.fragment
            and 0 < size <= MAX_BYTES
            and SHA.fullmatch(digest),
            f"Invalid Liberica asset pin for {name}",
        )
        assets.append(Asset(name, size, digest, url))
    return version, tuple(assets)


def runtime_assets(target):
    """Return the pinned JRE archive, corresponding source and CycloneDX SBOM."""
    return _assets(target)[1]


def fetch_inputs(target, destination):
    destination.mkdir(parents=True, exist_ok=True)
    for asset in runtime_assets(target):
        path = destination / asset.name
        if path.exists() or path.is_symlink():
            check_file(path, asset.sha256, asset.bytes)
        else:
            _download_asset(asset, path)


def _download_asset(asset, path):
    for attempt in range(3):
        # A timed-out transfer can leave a partial file. Give each attempt its own workspace.
        with tempfile.TemporaryDirectory(prefix="liberica-download-", dir=path.parent) as scratch:
            try:
                received = fetch_pinned_asset(asset.url, asset.sha256, asset.bytes, Path(scratch))
            except (TimeoutError, URLError) as error:
                reason = error.reason if isinstance(error, URLError) else error
                if attempt == 2 or not isinstance(reason, TimeoutError):
                    raise
            else:
                check_file(received, asset.sha256, asset.bytes)
                try:
                    os.link(received, path)
                except FileExistsError:
                    check_file(path, asset.sha256, asset.bytes)
                return
        time.sleep(attempt + 1)


def _members(archive, root):
    members = archive.infolist()
    require(1 < len(members) <= MAX_MEMBERS, "Unexpected Liberica JRE inventory size")
    names = set()
    expanded = 0
    for member in members:
        name = member.filename.removesuffix("/")
        parts = name.split("/")
        directory = member.is_dir()
        mode = stat.S_IFMT(member.external_attr >> 16)
        require(
            len(name) <= 240
            and len(parts) <= 32
            and parts[0] == root
            and all(
                COMPONENT.fullmatch(part)
                and not part.endswith(".")
                and not DOS_DEVICE.fullmatch(part.partition(".")[0])
                for part in parts
            )
            and (directory or len(parts) > 1)
            and mode in (0, stat.S_IFDIR if directory else stat.S_IFREG)
            and not member.external_attr & stat.FILE_ATTRIBUTE_REPARSE_POINT
            and member.flag_bits & 1 == 0
            and (not directory or member.file_size == 0),
            f"Unsupported Liberica JRE entry: {member.filename!r}",
        )
        require(name.upper() not in names, f"Duplicate Liberica JRE entry: {member.filename!r}")
        names.add(name.upper())
        expanded += member.file_size
        require(expanded <= MAX_BYTES, "Liberica JRE exceeds its expanded size limit")
        yield member, parts[1:]


def _file_version(data, name):
    """Read the fixed (locale-independent) version structure in a pinned vendor PE."""
    signature = struct.pack("<II", 0xFEEF04BD, 0x00010000)
    offset = data.find(signature)
    require(
        data.startswith(b"MZ") and 0 <= offset <= len(data) - 52 and data.find(signature, offset + 8) == -1,
        f"Expected one fixed file version in Liberica's {name}",
    )
    high, low = struct.unpack_from("<II", data, offset + 8)
    version = high >> 16, high & 0xFFFF, low >> 16, low & 0xFFFF
    require(version[0] == 14, f"Expected a Microsoft VC v14 file version in Liberica's {name}")
    return version


def _extract_runtime(path, version, target, destination):
    destination.mkdir(mode=0o700)
    crt_versions = {}
    root = "jre-" + version.partition("+")[0]
    with zipfile.ZipFile(path) as archive:
        for member, parts in _members(archive, root):
            if not parts:
                continue
            name = parts[-1].lower()
            if CRT_NAME.fullmatch(name):
                require(
                    not member.is_dir(), f"Unexpected runtime directory named like a Microsoft DLL: {member.filename}"
                )
                if name in VC_DLLS:
                    require(
                        parts == ["bin", name] and name not in crt_versions and member.file_size <= 16 * 1024**2,
                        f"Unexpected Liberica VC DLL: {member.filename}",
                    )
                    crt_versions[name] = _file_version(archive.read(member), name)
                continue
            output = destination.joinpath(*parts)
            if member.is_dir():
                output.mkdir(parents=True, exist_ok=True)
            else:
                output.parent.mkdir(parents=True, exist_ok=True)
                with archive.open(member) as source, output.open("xb") as retained:
                    shutil.copyfileobj(source, retained)
    required = VC_DLLS if target == "windows-x64" else VC_DLLS - {"vcruntime140_1.dll"}
    require(crt_versions.keys() == required, "Liberica JRE is missing its expected Microsoft VC v14 DLLs")
    release = release_properties((destination / "release").read_text(encoding="utf-8"))
    require(
        release.get("JAVA_RUNTIME_VERSION") == version
        and release.get("OS_NAME") == "Windows"
        and release.get("OS_ARCH") == TARGETS[target].java_arch
        and not any(name.startswith("javafx.") for name in release.get("MODULES", "").split()),
        "Liberica JRE does not identify the pinned standard Windows runtime",
    )
    return ".".join(map(str, max(crt_versions.values())))


def snapshot_runtime(target, vendor_dir, work, destination):
    """Keep verified vendor inputs in work and extract an absent runtime destination."""
    version, assets = _assets(target)
    runtime, source, sbom = assets
    work.mkdir(parents=True, exist_ok=True)
    for asset in assets:
        freeze_input(vendor_dir / asset.name, work / asset.name, asset.sha256, asset.bytes, asset.bytes)
    floor = _extract_runtime(work / runtime.name, version, target, destination)
    return {
        "version": version,
        "crtMinimum": floor,
        "runtimeSha256": runtime.sha256,
        "sourceName": source.name,
        "sourceSha256": source.sha256,
        "sbomName": sbom.name,
        "sbomSha256": sbom.sha256,
    }
