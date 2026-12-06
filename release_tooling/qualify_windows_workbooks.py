"""Compare installed and direct workbook execution on a native Windows runner."""

import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import subprocess
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import quote

from release_tooling.portable_pair import verify_pair
from release_tooling.portable_windows import MAX_BYTES, MODULE, SOURCE_PATCH, RuntimeInput, build, pack, snapshot_file

LIBERICA_TAG = "27.0.1.1+5"
VENDOR = {
    "amd64": ("windows-x64", "amd64", 78935305, "5f7e20eb44677010fd05eb6d57f450454b4ae8fee9c1f7e61f0ecb1c60d1ad2d"),
    "arm64": ("windows-arm64", "aarch64", 43812876, "6e575cd9191fb3b4257d10307a22f63b2aa54911fecb1d09ef5cba1270ba69ee"),
}


def sha256(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def download(url, output, size, expected):
    subprocess.run(
        [
            "curl.exe",
            "-q",
            "--proto",
            "=https",
            "--proto-redir",
            "=https",
            "-fLsS",
            "--retry",
            "2",
            "--max-time",
            "60",
            "--max-filesize",
            str(size),
            "-o",
            str(output),
            url,
        ],
        check=True,
        timeout=215,
    )
    if output.stat().st_size != size or sha256(output) != expected:
        raise ValueError(f"Length or SHA-256 differs for {output.name}")


def runtime_inventory(runtime):
    pending = [runtime]
    inventory = {}
    while pending:
        path = pending.pop()
        info = path.lstat()
        key = path.relative_to(runtime).as_posix()
        if stat.S_ISLNK(info.st_mode) or (getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT):
            raise ValueError(f"Unexpected runtime link or reparse point: {key}")
        if stat.S_ISDIR(info.st_mode):
            inventory[key] = None
            pending.extend(path.iterdir())
        elif stat.S_ISREG(info.st_mode):
            inventory[key] = (info.st_size, sha256(path))
        else:
            raise ValueError(f"Unexpected runtime entry: {key}")
    return inventory


def measure_openjdk_runtime(build_root):
    source = build_root / "source"
    runtime = build_root / "runtime"
    expected = (build_root / "expected-source").read_text(encoding="ascii").strip()
    source_revision = re.fullmatch(r"\.:git:([0-9a-f]{40})\+", expected)
    if (
        source_revision is None
        or (source / ".src-rev").read_text(encoding="ascii").strip() != expected
        or f'SOURCE="{expected}"' not in (runtime / "release").read_text(encoding="utf-8").splitlines()
    ):
        raise ValueError("The runner-local OpenJDK runtime must identify its verified source checkout")
    for name in ("LICENSE", "ADDITIONAL_LICENSE_INFO", "ASSEMBLY_EXCEPTION"):
        if (runtime / "legal" / "java.base" / name).read_bytes() != (source / name).read_bytes():
            raise ValueError(f"The runtime notice differs from the verified OpenJDK source: {name}")
    inventory = runtime_inventory(runtime)
    inventory_sha = hashlib.sha256(json.dumps(inventory, sort_keys=True, separators=(",", ":")).encode()).hexdigest()
    patch_sha = sha256(SOURCE_PATCH)
    print(
        f"OpenJDK qualification runtime {expected}, source patch SHA-256 {patch_sha}, "
        f"inventory SHA-256 {inventory_sha}",
        flush=True,
    )
    crt_minimum = (build_root / "msvc-minimum").read_text(encoding="ascii").strip()
    return RuntimeInput(runtime, source_revision.group(1), patch_sha, inventory_sha, crt_minimum)


def openjdk_package(root, build_root, target, version, jar, jar_sha):
    runtime = measure_openjdk_runtime(build_root)
    assets = root / "produced"
    produced = build(target, version, jar, jar_sha, runtime, assets)
    archive = assets / produced["archive"]
    installer = assets / produced["installer"]["name"]
    rebuilt = root / "independently-verified"
    rebuilt.mkdir()
    verified = verify_pair(
        target,
        version,
        archive,
        produced["archiveSha256"],
        installer,
        jar,
        jar_sha,
        build_root,
        rebuilt,
        windows_runtime=runtime,
    )
    if produced != verified:
        raise ValueError("Windows source-built ZIP and installer observations disagree after verification")
    print(
        f"OpenJDK qualification sealed ZIP SHA-256 {verified['archiveSha256']}, "
        f"installer SHA-256 {verified['installer']['sha256']}, retained JAR SHA-256 {jar_sha}",
        flush=True,
    )
    return installer, archive, rebuilt / f"gridgrind-{version}", verified


def liberica_package(root, target, version, jar, jar_sha, vendor_arch, size, expected):
    package = root / f"gridgrind-{version}"
    (package / "bin").mkdir(parents=True)
    (package / "lib").mkdir()
    vendor_name = f"bellsoft-jre{LIBERICA_TAG}-windows-{vendor_arch}.zip"
    vendor = root / vendor_name
    download(
        f"https://github.com/bell-sw/Liberica/releases/download/{quote(LIBERICA_TAG, safe='')}/"
        f"{quote(vendor_name, safe='')}",
        vendor,
        size,
        expected,
    )
    # The verified vendor archive is distinct from the ZIP consumed by the sealed installer.
    with zipfile.ZipFile(vendor) as archive:
        archive.extractall(root / "vendor")
    (root / "vendor" / "jre-27.0.1.1").rename(package / "runtime")
    shutil.copyfile(jar, package / "lib" / "gridgrind.jar")
    subprocess.run(
        ["go", "build", "-trimpath", "-o", str(package / "bin" / "gridgrind.exe"), "./cmd/gridgrind"],
        check=True,
        timeout=120,
        cwd=MODULE,
    )
    packaged = root / f"gridgrind-{version}-{target}.zip"
    pack(package, packaged)
    pins = json.dumps(
        {
            "target": target,
            "version": version,
            "bytes": packaged.stat().st_size,
            "archiveSha256": sha256(packaged),
            "jarSha256": jar_sha,
        },
        separators=(",", ":"),
    )
    installer = root / "installer.exe"
    subprocess.run(
        ["go", "build", "-trimpath", "-ldflags", f"-X 'main.packagePins={pins}'", "-o", str(installer), "."],
        check=True,
        timeout=120,
        cwd=MODULE,
    )
    return installer, packaged, package


def packager_commit():
    status = subprocess.check_output(
        ["git", "status", "--porcelain", "--untracked-files=normal"], cwd=MODULE, text=True, timeout=30
    )
    revision = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=MODULE, text=True, timeout=30).strip()
    if status or not re.fullmatch(r"[0-9a-f]{40}", revision):
        raise ValueError("Retaining a desktop kit requires a clean checkout of the packager")
    return revision


def retain_desktop_kit(output, archive, installer, verified, revision):
    output.mkdir()
    try:
        # Recheck the exact bytes after the native suite, including on cross-volume copies.
        checksum_rows = []
        for source, length, expected in (
            (archive, verified["archiveBytes"], verified["archiveSha256"]),
            (installer, verified["installer"]["bytes"], verified["installer"]["sha256"]),
        ):
            actual, _ = snapshot_file(source, output / source.name, MAX_BYTES, expected)
            if actual != length:
                raise ValueError(f"The tested asset length changed: {source.name}")
            checksum_rows.append(f"{expected}  {source.name}\n")
        (output / "SHA256SUMS").write_bytes("".join(sorted(checksum_rows)).encode("ascii"))
        record = {
            "formatVersion": 1,
            "role": "windows-desktop-qualification-kit",
            "packagerCommit": revision,
            "nativeWorkbookChecks": "passed",
            "desktopChecks": "pending",
            "package": verified,
        }
        receipt = output / "desktop-kit.json"
        receipt.write_bytes((json.dumps(record, sort_keys=True, indent=2) + "\n").encode("utf-8"))
    except Exception:
        shutil.rmtree(output)
        raise
    print(f"Desktop kit manifest SHA-256 {sha256(receipt)}", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("retained", type=Path)
    parser.add_argument("--openjdk-build", type=Path, help="Use the verified JRE built on this runner")
    parser.add_argument("--desktop-kit", type=Path, help="Retain the tested source-built pair in a new local directory")
    args = parser.parse_args()
    if args.desktop_kit is not None and (args.openjdk_build is None or os.path.lexists(args.desktop_kit)):
        parser.error("Desktop kit requires --openjdk-build and a new local output directory")
    revision = packager_commit() if args.desktop_kit is not None else None
    retained = args.retained
    jar = retained / "gridgrind.jar"
    jar_sha = sha256(jar)
    if (retained / "SHA256SUMS").read_text().split() != [jar_sha, "gridgrind.jar"]:
        raise ValueError("The retained qualification JAR SHA-256 differs")
    with zipfile.ZipFile(jar) as app:
        versions = [
            line.removeprefix("Implementation-Version: ")
            for line in app.read("META-INF/MANIFEST.MF").decode().splitlines()
            if line.startswith("Implementation-Version: ")
        ]
    if len(versions) != 1:
        raise ValueError("The retained JAR needs one implementation version")
    version = versions[0]
    arch = subprocess.check_output(["go", "env", "GOARCH"], text=True, cwd=MODULE).strip()
    target, vendor_arch, size, expected = VENDOR[arch]
    with tempfile.TemporaryDirectory(prefix="gridgrind-native-workbook-") as scratch:
        root = Path(scratch)
        if args.openjdk_build is not None:
            installer, packaged, package, verified = openjdk_package(
                root, args.openjdk_build, target, version, jar, jar_sha
            )
        else:
            installer, packaged, package = liberica_package(
                root, target, version, jar, jar_sha, vendor_arch, size, expected
            )
        subprocess.run(
            ["go", "test", "-count=1", "-v", "-run", "^TestSealedWorkbook$", "."],
            check=True,
            timeout=120,
            cwd=MODULE,
            env={
                **os.environ,
                "GRIDGRIND_QUALIFIED_INSTALLER": str(installer),
                "GRIDGRIND_QUALIFIED_ARCHIVE": str(packaged),
                "GRIDGRIND_QUALIFIED_MARKED": "yes" if args.openjdk_build is not None else "",
                "GRIDGRIND_QUALIFIED_PACKAGE": str(package),
            },
        )
        if args.desktop_kit is not None:
            retain_desktop_kit(args.desktop_kit, packaged, installer, verified, revision)


if __name__ == "__main__":
    main()
