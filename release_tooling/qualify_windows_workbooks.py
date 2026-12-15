"""Qualify the pinned Windows runtime and sealed package on a native runner."""

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from release_tooling.liberica_inputs import fetch_inputs, runtime_assets
from release_tooling.portable_archive import MAX_BYTES, ROOT
from release_tooling.portable_pair import verify_pair
from release_tooling.portable_targets import TARGETS, targets_for
from release_tooling.portable_windows import MODULE, build, pack, snapshot_file
from release_tooling.release_targets import read_release_input

WINDOWS_TARGET_BY_GOARCH = {TARGETS[name].goarch: name for name in targets_for("windows")}
SIGNATURE_SCRIPT = ROOT / "scripts/verify-windows-runtime-signatures.ps1"


def sha256(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def signature_command(runtime):
    return [
        "powershell.exe",
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-File",
        SIGNATURE_SCRIPT,
        "-Runtime",
        runtime,
    ]


def run_observed(command, **options):
    observed = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, **options)
    sys.stdout.buffer.write(observed.stdout)
    sys.stdout.buffer.flush()
    observed.check_returncode()
    return observed.stdout


def require_workbook_pass(transcript):
    lines = transcript.splitlines()
    passed = [line for line in lines if re.fullmatch(rb"--- PASS: TestSealedWorkbook \([0-9.]+s\)", line)]
    if (
        lines.count(b"=== RUN   TestSealedWorkbook") != 1
        or len(passed) != 1
        or any(line.lstrip().startswith(b"--- SKIP:") for line in lines)
    ):
        raise ValueError("Native workbook qualification must run and pass TestSealedWorkbook without skips")


def verify_signatures(runtime, unsigned_installer, scratch):
    # Python inherits PowerShell 7's module path without the adjustment that a direct
    # launch performs. Let Windows PowerShell 5.1 build its own default module path.
    environment = {key: value for key, value in os.environ.items() if key.upper() != "PSMODULEPATH"}
    transcript = run_observed(signature_command(runtime), timeout=300, env=environment)

    unsigned = scratch / "unsigned-runtime-control"
    unsigned.mkdir()
    shutil.copyfile(unsigned_installer, unsigned / unsigned_installer.name)
    rejected = subprocess.run(signature_command(unsigned), capture_output=True, text=True, timeout=60, env=environment)
    if rejected.returncode == 0 or "Authenticode status NotSigned" not in rejected.stderr:
        raise ValueError(
            f"Signature validation did not reject the unsigned control: {rejected.stdout}{rejected.stderr}"
        )
    print("Authenticode negative control rejected the unsigned installer.", flush=True)
    return transcript


def verify_microsoft_dll_refusal(target, vendor, package, output):
    jre, _, _ = runtime_assets(target)
    injected = package / "runtime/bin/vcruntime140.dll"
    with zipfile.ZipFile(vendor / jre.name) as archive:
        members = [entry for entry in archive.infolist() if entry.filename.casefold().endswith("/bin/vcruntime140.dll")]
        if len(members) != 1 or members[0].is_dir():
            raise ValueError("The vendor JRE does not identify one vcruntime140.dll for the packaging control")
        with archive.open(members[0]) as source, injected.open("xb") as destination:
            shutil.copyfileobj(source, destination)
    try:
        try:
            pack(package, output)
        except ValueError as error:
            if "Microsoft runtime DLL" not in str(error) or "vcruntime140.dll" not in str(error):
                raise
            print(f"Packager negative control rejected the app-local DLL: {error}", flush=True)
            return str(error)
        else:
            raise ValueError("The Windows packager accepted the injected app-local vcruntime140.dll")
    finally:
        injected.unlink()


def retain_runtime_evidence(output, target, vendor, verified, signatures, workbook, crt_refusal):
    output.mkdir()
    try:
        _, source, sbom = runtime_assets(target)
        files = []
        for asset in (source, sbom):
            size, digest = snapshot_file(vendor / asset.name, output / asset.name, asset.bytes, asset.sha256)
            if size != asset.bytes:
                raise ValueError(f"The verified runtime evidence length changed: {asset.name}")
            files.append({"name": asset.name, "bytes": size, "sha256": digest})
        for name, transcript in (("authenticode.log", signatures), ("workbook.log", workbook)):
            path = output / name
            path.write_bytes(transcript)
            files.append({"name": name, "bytes": len(transcript), "sha256": sha256(path)})
        record = {
            "formatVersion": 1,
            "role": "windows-runtime-qualification",
            "target": target,
            "package": verified,
            "unsignedImageControl": "NotSigned",
            "microsoftDllRefusal": crt_refusal,
            "files": files,
        }
        receipt = output / "runtime-qualification.json"
        receipt.write_bytes((json.dumps(record, sort_keys=True, indent=2) + "\n").encode("utf-8"))
    except Exception:
        shutil.rmtree(output)
        raise
    print(f"Runtime qualification manifest SHA-256 {sha256(receipt)}", flush=True)


def qualify_package(scratch, target, version, jar, jar_sha, evidence=None):
    vendor = scratch / "vendor"
    fetch_inputs(target, vendor)
    assets = scratch / "produced"
    produced = build(target, version, jar, jar_sha, vendor, assets)
    archive = assets / produced["archive"]
    installer = assets / produced["installer"]["name"]
    rebuilt = scratch / "independently-verified"
    rebuilt.mkdir()
    verified = verify_pair(
        target, version, archive, produced["archiveSha256"], installer, jar, jar_sha, vendor, rebuilt
    )
    if produced != verified:
        raise ValueError("Windows ZIP and installer observations disagree after verification")
    package = rebuilt / f"gridgrind-{version}"

    print(
        f"{target} ZIP {verified['archiveBytes']} bytes, SHA-256 {verified['archiveSha256']}, "
        f"installer SHA-256 {verified['installer']['sha256']}, retained JAR SHA-256 {jar_sha}",
        flush=True,
    )
    signatures = verify_signatures(package / "runtime", installer, scratch)
    workbook = run_observed(
        ["go", "test", "-count=1", "-v", "-run", "^TestSealedWorkbook$", "."],
        timeout=240,
        cwd=MODULE,
        env={
            **os.environ,
            "GRIDGRIND_QUALIFIED_INSTALLER": str(installer),
            "GRIDGRIND_QUALIFIED_ARCHIVE": str(archive),
            "GRIDGRIND_QUALIFIED_PACKAGE": str(package),
        },
    )
    require_workbook_pass(workbook)
    from release_tooling.publication_race import race

    race(package / "bin" / "gridgrind.exe", 50, scratch / "publication-race")
    crt_refusal = verify_microsoft_dll_refusal(target, vendor, package, scratch / "rejected.zip")
    if evidence is not None:
        retain_runtime_evidence(evidence, target, vendor, verified, signatures, workbook, crt_refusal)
    return installer, archive, verified


def packager_commit():
    status = subprocess.check_output(
        ["git", "status", "--porcelain", "--untracked-files=normal"], cwd=MODULE, text=True, timeout=30
    )
    revision = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=MODULE, text=True, timeout=30).strip()
    if status or not re.fullmatch(r"[0-9a-f]{40}", revision):
        raise ValueError("Retaining a desktop kit requires a clean checkout of the packager")
    return revision


def retain_desktop_kit(output, archive, installer, verified, release_input):
    identity = release_input["identity"]
    target = verified["target"]
    revision = packager_commit()
    if (
        not TARGETS[target].gated
        or revision != identity["sourceCommit"]
        or verified["version"] != identity["version"]
        or "sha256:" + verified["jarSha256"] != release_input["jar"]["sha256"]
    ):
        raise ValueError("The gated desktop kit differs from its retained release inputs")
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
            "formatVersion": 2,
            "role": "windows-desktop-qualification-kit",
            "packagerCommit": revision,
            "releaseIdentity": identity,
            "retainedJar": release_input["stage"],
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
    parser.add_argument("--release-input", type=Path, help="Verified retained release JAR receipt")
    parser.add_argument("--desktop-kit", type=Path, help="Retain the tested release pair in a new local directory")
    parser.add_argument("--evidence", type=Path, help="Retain the source archive, SBOM, and native qualification logs")
    args = parser.parse_args()
    if (args.release_input is None) != (args.desktop_kit is None):
        parser.error("--desktop-kit requires --release-input and vice versa")
    if args.desktop_kit is not None and os.path.lexists(args.desktop_kit):
        parser.error("Choose a new local output directory for --desktop-kit")
    if args.evidence is not None and os.path.lexists(args.evidence):
        parser.error("Choose a new local output directory for --evidence")
    release_input = None
    if args.release_input is not None:
        jar, release_input = read_release_input(args.release_input, args.retained)
        jar_sha = release_input["jar"]["sha256"].removeprefix("sha256:")
    else:
        jar = args.retained / "gridgrind.jar"
        jar_sha = sha256(jar)
        if (args.retained / "SHA256SUMS").read_text().split() != [jar_sha, "gridgrind.jar"]:
            raise ValueError("The retained qualification JAR SHA-256 differs")
    with zipfile.ZipFile(jar) as app:
        versions = [
            line.removeprefix("Implementation-Version: ")
            for line in app.read("META-INF/MANIFEST.MF").decode().splitlines()
            if line.startswith("Implementation-Version: ")
        ]
    if len(versions) != 1:
        raise ValueError("The retained JAR needs one implementation version")
    if release_input is not None and versions[0] != release_input["identity"]["version"]:
        raise ValueError("The retained JAR version differs from the release identity")
    system, arch = subprocess.check_output(["go", "env", "GOOS", "GOARCH"], text=True, cwd=MODULE).splitlines()
    if system != "windows" or arch not in WINDOWS_TARGET_BY_GOARCH:
        raise ValueError("Windows qualification requires native Go on x64 or ARM64")
    with tempfile.TemporaryDirectory(prefix="gridgrind-native-workbook-") as directory:
        installer, archive, verified = qualify_package(
            Path(directory), WINDOWS_TARGET_BY_GOARCH[arch], versions[0], jar, jar_sha, args.evidence
        )
        if args.desktop_kit is not None:
            retain_desktop_kit(args.desktop_kit, archive, installer, verified, release_input)


if __name__ == "__main__":
    main()
