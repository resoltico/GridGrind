"""Bounded input, inventory and ordinary tar transport for portable distributions."""

import gzip
import hashlib
import json
import os
import posixpath
import re
import stat
import tarfile
import zipfile
from pathlib import Path
from urllib import parse as urlparse
from urllib import request

ROOT = Path(__file__).resolve().parents[1]
PINS_FILE = ROOT / "release/container-runtime.properties"
VERSION = re.compile(r"[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9]+(?:[.+-][A-Za-z0-9]+)*)?")
SHA = re.compile(r"[a-f0-9]{64}")
COMPONENT = re.compile(r"[A-Za-z0-9_+.-]+")
MAX_MEMBERS = 4096
MAX_BYTES = 1024**3


class HttpsOnly(request.HTTPRedirectHandler):
    def redirect_request(self, request, fp, code, message, headers, url):
        require(urlparse.urlsplit(url).scheme == "https", "Download redirects must use HTTPS")
        return super().redirect_request(request, fp, code, message, headers, url)


def fetch_pinned_asset(url, expected, limit, destination):
    parsed = urlparse.urlsplit(url)
    require(parsed.scheme == "https" and parsed.netloc == "github.com", "Expected a pinned GitHub HTTPS asset")
    target = destination / parsed.path.rsplit("/", 1)[-1]
    sha = hashlib.sha256()
    count = 0
    with request.build_opener(HttpsOnly()).open(url, timeout=60) as response, target.open("xb") as output:
        for block in iter(lambda: response.read(1024 * 1024), b""):
            count += len(block)
            require(count <= limit, "Asset exceeded its size bound")
            output.write(block)
            sha.update(block)
    require(sha.hexdigest() == expected, "Asset differs from the committed pin")
    return target


def require(condition, message):
    if not condition:
        raise ValueError(message)


def encoded(data):
    return (json.dumps(data, sort_keys=True, separators=(",", ":"), ensure_ascii=True) + "\n").encode("ascii")


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def regular_file(info):
    return stat.S_ISREG(info.st_mode) and not (
        getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT
    )


def check_file(path, expected=None, size=None):
    info = path.lstat() if path.exists() or path.is_symlink() else None
    require(info is not None and regular_file(info), f"Required regular input is missing: {path}")
    require(info.st_size <= MAX_BYTES and (size is None or info.st_size == size), f"Unexpected input size: {path}")
    actual = digest(path)
    require(expected is None or actual == expected, f"SHA-256 differs: {path}")
    return actual


def freeze_input(source, destination, expected, limit, exact_size=None):
    before = source.lstat() if source.exists() or source.is_symlink() else None
    require(before is not None and regular_file(before), f"Required regular input is missing: {source}")
    flags = os.O_RDONLY | getattr(os, "O_NONBLOCK", 0) | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_BINARY", 0)
    with os.fdopen(os.open(source, flags), "rb") as current:
        info = os.fstat(current.fileno())
        require(
            regular_file(info) and os.path.samestat(before, info) and info.st_size <= limit,
            f"Unexpected input size, type or object: {source}",
        )
        remaining = limit + 1
        with destination.open("xb") as frozen:
            while remaining:
                chunk = current.read(min(remaining, 1024 * 1024))
                if not chunk:
                    break
                frozen.write(chunk)
                remaining -= len(chunk)
    require(remaining, f"Input grew beyond the staging limit: {source}")
    check_file(destination, expected, exact_size)
    return destination


def archive_members(archive, root, vendor=False, *, legal_aliases=False):
    """Accept explicit directory parents and only the enabled upstream exceptions."""
    directories = set()
    names = set()
    total = 0
    members = []
    kinds = (tarfile.DIRTYPE, tarfile.REGTYPE, tarfile.SYMTYPE) if legal_aliases else (tarfile.DIRTYPE, tarfile.REGTYPE)
    while True:
        header = archive.read(512)
        require(len(header) == 512, "Truncated archive header")
        if header == bytes(512):
            break
        require(
            header[156:157] in kinds and header[257:265] in (tarfile.POSIX_MAGIC, tarfile.GNU_MAGIC),
            "Archive extension, hidden record or special node is unsupported",
        )
        member = tarfile.TarInfo.frombuf(header, "ascii", "strict")
        raw_name = header[:100].partition(b"\0")[0]
        if header[257:265] == tarfile.POSIX_MAGIC:
            prefix = header[345:500].partition(b"\0")[0]
            if prefix:
                raw_name = prefix + b"/" + raw_name
        canonical_name = member.name.encode("ascii")
        require(
            raw_name == canonical_name or (member.isdir() and raw_name == canonical_name + b"/"),
            "Archive member name is not canonical",
        )
        parts = member.name.split("/")
        require(
            len(member.name) <= 240
            and len(parts) <= 32
            and parts[0] == root
            and all(COMPONENT.fullmatch(part) and part not in {".", ".."} for part in parts),
            f"Unsafe archive name: {member.name!r}",
        )
        require(member.name.lower() not in names, f"Duplicate or aliased archive member: {member.name}")
        legal_link = member.issym() and len(parts) >= 3 and parts[1] == "legal" and member.size == 0
        require(
            legal_link
            or (
                not member.linkname
                and ((member.isdir() and member.size == 0) or (member.isfile() and len(parts) > 1 and member.size >= 0))
            ),
            f"Unsupported archive node: {member.name}",
        )
        require(
            len(parts) == 1 or "/".join(parts[:-1]) in directories,
            f"Archive member has no preceding directory parent: {member.name}",
        )
        modes = {0o755} if member.isdir() else {0o444, 0o644, 0o755}
        require(
            member.mode in ({0o777} if legal_link else modes) or (vendor and member.isdir() and member.mode == 0o2755),
            f"Unsupported archive mode: {member.name}",
        )
        total += member.size
        require(len(members) < MAX_MEMBERS and total <= MAX_BYTES, "Archive exceeds its inventory limits")
        names.add(member.name.lower())
        if member.isdir():
            directories.add(member.name)
        member.offset_data = archive.tell()
        members.append(member)
        archive.seek(((member.size + 511) // 512) * 512, 1)
    require(root in directories and len(members) > 1, "Expected one populated archive root")
    # Reject hidden members after a premature zero block and bound decompression of padding.
    # When the first zero header is the last block of a record, the second
    # header can occupy the first block of a new, fully padded record.
    max_padding = tarfile.RECORDSIZE if archive.tell() % tarfile.RECORDSIZE == 0 else tarfile.RECORDSIZE - 512
    padding = archive.read(max_padding + 1)
    require(512 <= len(padding) <= max_padding and not any(padding), "Invalid archive end or padding")
    return members


def legal_materializations(members, root):
    by_name = {member.name: member for member in members}
    aliases = {}
    for member in members:
        if not member.issym():
            continue
        parts = member.linkname.split("/")
        target_name = posixpath.normpath(posixpath.join(posixpath.dirname(member.name), member.linkname))
        target = by_name.get(target_name)
        require(
            parts[0] == ".."
            and len(parts) == 3
            and all(COMPONENT.fullmatch(part) and part not in {".", ".."} for part in parts[1:])
            and target_name.startswith(root + "/legal/")
            and target is not None
            and target.isfile()
            and target.mode in {0o444, 0o644},
            f"Unsupported vendor legal alias: {member.name}",
        )
        aliases[member.name] = target
    require(
        sum(member.size for member in members) + sum(member.size for member in aliases.values()) <= MAX_BYTES,
        "Materialized archive exceeds its size limit",
    )
    return aliases


def extract(path, destination, root, vendor=False, *, legal_aliases=False):
    """Validate every header first, then extract just the approved ordinary file bytes."""
    with gzip.open(path, "rb") as archive:
        members = archive_members(archive, root, vendor, legal_aliases=legal_aliases)
        aliases = legal_materializations(members, root) if legal_aliases else {}
        for member in members:
            target = destination / member.name
            if member.isdir():
                target.mkdir()
                target.chmod(0o755)
            else:
                content = aliases.get(member.name, member)
                archive.seek(content.offset_data)
                with target.open("xb") as output:
                    remaining = content.size
                    while remaining:
                        chunk = archive.read(min(remaining, 1024 * 1024))
                        require(chunk, "Truncated archive payload")
                        output.write(chunk)
                        remaining -= len(chunk)
                target.chmod(content.mode)
    return destination / root


def inventory(root):
    records = {}
    for path in sorted(root.rglob("*")):
        name = path.relative_to(root).as_posix()
        info = path.lstat()
        mode = stat.S_IMODE(info.st_mode)
        if stat.S_ISDIR(info.st_mode):
            records[name] = ["d", mode]
        else:
            require(stat.S_ISREG(info.st_mode) and info.st_nlink == 1, f"Unsupported image node: {name}")
            records[name] = ["f", mode, info.st_size, digest(path)]
    return records


def retained_legal(jar, version, destination):
    destination.mkdir()
    with zipfile.ZipFile(jar) as archive:
        manifest = archive.getinfo("META-INF/MANIFEST.MF")
        require(manifest.file_size <= 256 * 1024, "Retained JAR manifest exceeds its limit")
        headers = archive.read(manifest).decode("utf-8").splitlines()
        require(
            [line for line in headers if line.startswith("Implementation-Version: ")]
            == ["Implementation-Version: " + version],
            "Retained JAR release version differs",
        )
        legal = [item for item in archive.infolist() if item.filename.startswith("licenses/") and not item.is_dir()]
        require(0 < len(legal) <= 64, "Expected the release JAR legal inventory")
        names = set()
        for item in legal:
            name = item.filename.removeprefix("licenses/")
            require(
                COMPONENT.fullmatch(name)
                and name not in {".", ".."}
                and name.lower() not in names
                and item.file_size <= 1024 * 1024,
                "Invalid retained JAR legal entry",
            )
            (destination / name).write_bytes(archive.read(item))
            names.add(name.lower())
    require({"license", "project-notice.md", "notice"} <= names, "Retained JAR legal material is incomplete")
    return destination


def make_archive(image, output):
    def normalize(member):
        member.uid = member.gid = member.mtime = 0
        member.uname = member.gname = ""
        return member

    with output.open("xb") as target, gzip.GzipFile(filename="", fileobj=target, mode="wb", mtime=0) as compressed:
        with tarfile.open(fileobj=compressed, mode="w", format=tarfile.USTAR_FORMAT) as archive:
            archive.add(image, arcname=image.name, filter=normalize)
