"""Stage retained JARs and assemble or verify the local five-target join."""

import argparse
import os
import re
import shutil
import subprocess
import tarfile
import tempfile
import zipfile
from pathlib import Path

from release_tooling import portable_macos_evidence as macos_evidence
from release_tooling import portable_windows_bootstrap as windows_bootstrap
from release_tooling import prepare_container_sources as vendor_sources
from release_tooling.native_acceptance import verify_linux_jvm_denials
from release_tooling.portable_archive import MAX_BYTES, PINS_FILE, fetch_pinned_asset
from release_tooling.portable_bootstrap import SYSTEMS, format_bootstrap
from release_tooling.portable_linux_lifecycle_evidence import verify_linux_lifecycle
from release_tooling.portable_pair import verify_pair
from release_tooling.portable_targets import TARGETS, asset_names, target_job, target_role
from release_tooling.portable_workbook_evidence import verify_workbooks
from release_tooling.release_candidate import (
    LINUX_STAGE,
    Github,
    canonical,
    digest,
    exact,
    identity,
    inventory,
    load_delivery,
    platform_neutral_asset_names,
    positive,
    read_json,
    require,
    role_name,
    service_artifact,
    sha_bytes,
    sha_file,
    source_asset_names,
    write_json,
)
from release_tooling.release_delivery import verify_launcher_archives, verify_retained_execution
from release_tooling.release_oci import inspect, runtime_jar_payload, source_payload, unpack
from release_tooling.release_pair import download_role, expected_identity

JAR_ROLE = "retained-jar"
RETAINED_FILES = frozenset({"gridgrind.jar", "retained-jar.json"})
RECEIPT = "qualification.json"
FIVE_TARGET_ROLE = "five-target-candidate"
FIVE_TARGET_QA_ROLE = "five-target-qa"
SEAL_JOB = "Assemble the five-target candidate"
LINUX_CHECKSUMS = "evidence/linux-stage-SHA256SUMS"
POSIX_ROLES = {LINUX_STAGE, JAR_ROLE, *(target_role(target) for target in SYSTEMS)}
FIVE_TARGET_ROLES = {LINUX_STAGE, JAR_ROLE, *(target_role(target) for target in TARGETS)}


def stage_jar(source, output, linux_ref):
    reference(linux_ref)
    verified = load_delivery(source, LINUX_STAGE)
    retained = next((row for row in verified["inventory"] if row["path"] == "assets/gridgrind.jar"), None)
    require(retained is not None, "Verified Linux delivery has no retained JAR")
    row = {**retained, "path": "gridgrind.jar"}
    output.mkdir(mode=0o700)
    shutil.copyfile(source / retained["path"], output / row["path"])
    verify_asset(row, output, "gridgrind.jar")
    write_json(
        output / "retained-jar.json",
        {
            "formatVersion": 2,
            "identity": verified["identity"],
            "jar": row,
            "linuxStage": linux_ref,
            "linuxManifestSha256": sha_file(source / (LINUX_STAGE + ".json")),
        },
    )


def reference(row):
    exact(row, ("id", "digest"))
    positive(row["id"])
    digest(row["digest"])
    return row


def verify_host(target, value):
    cell = TARGETS[target]
    exact(value, ("system", "release", "build", "machine", "process", "filesystem", "native"))
    require(
        value["system"] == cell.system
        and type(value["release"]) is str
        and re.fullmatch(cell.release, value["release"])
        and type(value["build"]) is str
        and value["build"].strip()
        and value["machine"] == value["process"] == cell.machine
        and value["filesystem"] == cell.filesystem
        and value["native"] is True,
        f"Unqualified native host for {target}",
    )


def required_suites(target):
    return {f"A{n}" for n in range(1, 11) if n != 8 or TARGETS[target].system == "Windows 11"}


def verify_asset(row, folder, name):
    exact(row, ("path", "size", "sha256"))
    require(
        row["path"] == name and type(row["size"]) is int and 0 < row["size"] <= MAX_BYTES,
        f"Wrong asset name or size for {name}",
    )
    path = folder / name
    require(
        path.is_file()
        and not path.is_symlink()
        and path.stat().st_size == row["size"]
        and sha_file(path) == digest(row["sha256"]),
        f"Asset bytes differ for {name}",
    )
    return path


def inspect_target(payload, target, ident, stage, jar, jar_sha, vendor_dir):
    proof = read_json(payload / RECEIPT, 16 * 1024)
    require(
        isinstance(proof, dict) and type(proof.get("formatVersion")) is int and proof["formatVersion"] == 2,
        "Expected typed native qualification evidence",
    )
    exact(proof, ("formatVersion", "identity", "target", "stage", "jarSha256", "host", "archive", "installer"))
    require(
        canonical(proof["identity"]) == canonical(ident)
        and proof["target"] == target
        and canonical(proof["stage"]) == canonical(stage)
        and proof["jarSha256"] == jar_sha,
        f"Qualification belongs to another target, source, attempt, stage or JAR: {target}",
    )
    verify_host(target, proof["host"])
    archive, installer = asset_names(ident["version"], target)
    image = verify_asset(proof["archive"], payload, archive)
    helper = verify_asset(proof["installer"], payload, installer)
    actual = {row["path"] for row in inventory(payload)}
    with tempfile.TemporaryDirectory(prefix="gridgrind-target-package-") as scratch:
        reconstructed = verify_pair(
            target,
            ident["version"],
            image,
            proof["archive"]["sha256"][7:],
            helper,
            jar,
            jar_sha[7:],
            vendor_dir,
            Path(scratch),
        )
    if target == "macos-arm64":
        names, controls = macos_evidence.verify_role(payload, proof, reconstructed)
    else:
        names, controls = verify_workbooks(payload, proof)
    additional = {}
    if target.startswith("linux-"):
        retained = read_json(jar.parent / "retained-jar.json", 16 * 1024)
        lifecycle_names, lifecycle_controls = verify_linux_lifecycle(payload, proof, retained)
        denial_names, denial_controls = verify_linux_jvm_denials(payload, proof)
        names |= lifecycle_names | denial_names
        additional = {"lifecycleControls": lifecycle_controls, "jvmDenialControls": denial_controls}
    require(actual == names | {RECEIPT, archive, installer}, f"Unexpected or missing target payload files: {target}")
    return {
        "receiptSha256": sha_file(payload / RECEIPT),
        "archive": proof["archive"],
        "installer": proof["installer"],
        "workbookComparisons": controls,
        **additional,
    }


def target_receipt(payload, target, ident, stage, jar, jar_sha, vendor_dir):
    inspect_target(payload, target, ident, stage, jar, jar_sha, vendor_dir)
    # The current workbook comparison covers part of A9. No complete native
    # suite can be credited from it, even when every recorded workload passes.
    raise ValueError(
        f"Complete native qualification evidence is unavailable for {target}: "
        + ", ".join(sorted(required_suites(target)))
    )


def require_protected_source(api, ident):
    api.validate_run(ident, False)
    branch = api.get("/branches/main")
    require(
        branch.get("protected") is True and branch.get("commit", {}).get("sha") == ident["sourceCommit"],
        "Protected main differs from the intended source",
    )


def require_preparation(api, ident, jobs=()):
    require_protected_source(api, ident)
    api.require_jobs(ident, {"Prepare Linux delivery", *jobs})


def download_exact_role(api, ident, role, ref, output):
    expected_files = RETAINED_FILES if role == JAR_ROLE else None
    service = download_role(api, ident, ref["id"], ref["digest"], role, output, expected_files=expected_files)
    require(service == ref, f"Artifact service identity differs for {role}")
    return output


def verify_retained_jar(stage, ident, linux_ref):
    retained = read_json(stage / "retained-jar.json", 16 * 1024)
    exact(retained, ("formatVersion", "identity", "jar", "linuxStage", "linuxManifestSha256"))
    require(
        type(retained["formatVersion"]) is int
        and retained["formatVersion"] == 2
        and canonical(retained["identity"]) == canonical(ident),
        "Retained JAR stage belongs to another source or attempt",
    )
    require(
        reference(retained["linuxStage"]) == linux_ref,
        "Retained JAR stage names a different Linux delivery service artifact",
    )
    digest(retained["linuxManifestSha256"])
    jar = verify_asset(retained["jar"], stage, "gridgrind.jar")
    require(
        {row["path"] for row in inventory(stage)} == RETAINED_FILES, "Unexpected bytes in the small retained JAR stage"
    )
    return retained, jar


def fetch_retained_jar(api, ident, jar_ref, linux_ref, output):
    """Fetch only the measured JAR role for a native job after its trusted producer succeeds."""
    identity(ident)
    reference(jar_ref)
    reference(linux_ref)
    require(jar_ref["id"] != linux_ref["id"], "Duplicate artifact service roles")
    require(not os.path.lexists(output), "Choose a new retained JAR directory")
    require_preparation(api, ident)
    linux = service_artifact(api.artifact(linux_ref["id"]), role_name(LINUX_STAGE, ident), ident)
    require(linux == linux_ref, "Artifact service identity differs for the linked Linux delivery")
    with tempfile.TemporaryDirectory(prefix=".gridgrind-fetch-jar-", dir=output.parent) as scratch:
        stage = download_exact_role(api, ident, JAR_ROLE, jar_ref, Path(scratch) / JAR_ROLE)
        retained, jar = verify_retained_jar(stage, ident, linux_ref)
        output.mkdir(mode=0o700)
        try:
            jar.rename(output / jar.name)
            # Consumers accept the directory only when its verified receipt exists.
            (stage / "retained-jar.json").rename(output / "retained-jar.json")
        except OSError:
            shutil.rmtree(output)
            raise
    return {
        "identity": ident,
        "stage": jar_ref,
        "linuxStage": linux_ref,
        "linuxManifestSha256": retained["linuxManifestSha256"],
        "jar": retained["jar"],
    }


def distinct_references(references, roles):
    exact(references, roles)
    refs = {role: reference(row) for role, row in references.items()}
    require(len({row["id"] for row in refs.values()}) == len(refs), "Duplicate artifact service roles")
    return refs


def discover_roles(api, ident, roles):
    expected_names = {role_name(role, ident): role for role in roles}
    refs = {}
    for page in range(1, 21):
        response = api.get("/actions/runs/%s/artifacts?per_page=100&page=%s" % (ident["runId"], page))
        rows = response.get("artifacts")
        require(isinstance(rows, list) and all(isinstance(row, dict) for row in rows), "Invalid artifact service list")
        for row in rows:
            role = expected_names.get(row.get("name"))
            if role is not None:
                require(role not in refs, f"Ambiguous artifact service role: {role}")
                refs[role] = service_artifact(api.artifact(positive(row.get("id"))), row["name"], ident)
                require(refs[role]["id"] == row["id"], "Artifact service returned another identifier")
        if len(rows) < 100:
            return distinct_references(refs, roles)
    raise ValueError("Artifact pagination exceeds bound")


def fetch_posix_vendors(output):
    output.mkdir(mode=0o700)
    pins = vendor_sources.runtime_pins(PINS_FILE)
    for prefix in ("TEMURIN_MAC_ARM64_", "TEMURIN_LINUX_AMD64_", "TEMURIN_LINUX_ARM64_"):
        for kind, limit in (("", int(pins[prefix + "BYTES"])), ("METADATA_", 1024**2), ("CHECKSUM_", 1024)):
            fetch_pinned_asset(pins[prefix + kind + "URL"], pins[prefix + kind + "SHA256"], limit, output)


def inspect_posix_roles(api, ident, work, vendor_dir=None):
    identity(ident)
    require_preparation(api, ident, {target_job(target) for target in SYSTEMS})
    refs = discover_roles(api, ident, POSIX_ROLES)
    fetched = fetch_retained_jar(api, ident, refs[JAR_ROLE], refs[LINUX_STAGE], work / JAR_ROLE)
    jar = work / JAR_ROLE / "gridgrind.jar"
    jar_sha = fetched["jar"]["sha256"]
    if vendor_dir is None:
        vendor_dir = work / "vendor"
        fetch_posix_vendors(vendor_dir)
    reports = {}
    for target in SYSTEMS:
        role = target_role(target)
        payload = download_exact_role(api, ident, role, refs[role], work / role)
        reports[target] = {
            "service": refs[role],
            **inspect_target(payload, target, ident, refs[JAR_ROLE], jar, jar_sha, vendor_dir),
        }
    return {
        "role": "native-posix-preflight",
        "identity": ident,
        "stage": refs[JAR_ROLE],
        "linuxStage": refs[LINUX_STAGE],
        "jarSha256": jar_sha,
        "targets": reports,
    }


def verify_roles(api, ident, references, work, vendor_dir):
    identity(ident)
    refs = distinct_references(references, FIVE_TARGET_ROLES)
    require_preparation(api, ident, {target_job(target) for target in TARGETS})

    def download(role):
        return download_exact_role(api, ident, role, refs[role], work / role)

    retained, jar = verify_retained_jar(download(JAR_ROLE), ident, refs[LINUX_STAGE])
    jar_sha = retained["jar"]["sha256"]
    linux = download(LINUX_STAGE)
    neutral = verify_neutral_delivery(linux, ident, retained, jar_sha)
    bound = {}
    for target in TARGETS:
        role = target_role(target)
        checked = target_receipt(download(role), target, ident, refs[JAR_ROLE], jar, jar_sha, vendor_dir)
        bound[target] = {"service": refs[role], **checked}
    return {"identity": ident, "stage": refs[JAR_ROLE], "jarSha256": jar_sha, "linux": neutral, "targets": bound}


def asset_checksums(rows):
    return "".join(
        f"{row['sha256'][7:]}  {name.removeprefix('assets/')}\n"
        for name, row in sorted(rows.items())
        if name.startswith("assets/") and name != "assets/SHA256SUMS"
    ).encode()


def verify_neutral_delivery(linux, ident, retained, jar_sha):
    manifest_sha = sha_file(linux / (LINUX_STAGE + ".json"))
    require(
        manifest_sha == digest(retained["linuxManifestSha256"]),
        "Linux delivery manifest differs from the retained JAR stage",
    )
    delivery = load_delivery(linux, LINUX_STAGE)
    require(canonical(delivery["identity"]) == canonical(ident), "Linux delivery belongs to another source or attempt")
    verify_neutral_artifacts(linux, delivery, jar_sha)
    verify_retained_execution(linux, delivery["checks"])
    return {
        "service": retained["linuxStage"],
        "manifestSha256": manifest_sha,
        "inventorySha256": delivery["inventorySha256"],
        "oci": delivery["oci"],
    }


def verify_neutral_artifacts(linux, delivery, jar_sha):
    """Check payload semantics in a Linux delivery whose inventory was verified."""
    ident = delivery["identity"]
    version = ident["version"]
    rows = {row["path"]: row for row in delivery["inventory"]}
    require(
        {name for name in rows if name.startswith("assets/")}
        == {"assets/" + name for name in platform_neutral_asset_names(version)},
        "Wrong platform-neutral asset inventory",
    )
    require(rows["assets/gridgrind.jar"]["sha256"] == jar_sha, "Linux delivery carries a different retained JAR")
    require(
        (linux / "assets/SHA256SUMS").stat().st_size <= 16 * 1024
        and (linux / "assets/SHA256SUMS").read_bytes() == asset_checksums(rows),
        "Linux delivery checksums differ",
    )
    verify_launcher_archives(linux / "assets", version, jar_sha)

    # Compare the Linux producer's evidence with the delivered bytes.
    report = read_json(linux / "evidence/delivery-content.json")
    source_name = f"gridgrind-{version}-sources.tar.gz"
    source = report["ownedSource"]
    require(
        report["status"] == "PASS"
        and report["jarSha256"] == jar_sha
        and source["commit"] == ident["sourceCommit"]
        and source["name"] == source_name
        and source["sha256"] == rows["assets/" + source_name]["sha256"],
        "Linux source or content evidence differs from the delivery",
    )
    sbom = read_json(linux / "evidence/oci-source-sbom.json")
    source_manifest = f"assets/gridgrind-container-sources-{version}.manifest.json"
    require(
        sbom["status"] == "PASS" and sbom["sourceManifestSha256"] == rows[source_manifest]["sha256"],
        "Linux corresponding-source manifest differs from OCI evidence",
    )
    oci = delivery["oci"]
    inspections = {}
    for role, record in oci.items():
        require(record["path"] == f"oci/{role}.oci.tar", "Unexpected Linux OCI archive role")
        result = read_json(linux / f"evidence/{role}-inspection.json")
        with tempfile.TemporaryDirectory(prefix=f"gridgrind-join-{role}-") as scratch:
            layout = Path(scratch) / "layout"
            root = unpack(linux / record["path"], layout)
            require(root["digest"] == record["root"], f"Delivered {role} OCI root differs from Linux stage evidence")
            actual = inspect(layout, root, role)
            require(
                actual["graphSha256"] == record["graphSha256"] == sbom[role + "GraphSha256"]
                and canonical(result) == canonical({key: actual[key] for key in ("graph", "graphSha256", "platforms")}),
                f"Delivered {role} OCI graph or platform evidence differs",
            )
            if role == "runtime":
                runtime_jar_payload(layout, actual, jar_sha)
            else:
                source_payload(layout, actual, [linux / "assets" / name for name in source_asset_names(version)])
        inspections[role] = actual["platforms"]
    runtime = oci["runtime"]["root"]
    tested = read_json(linux / "evidence/runtime-test-bindings.json")
    platforms = {"linux/amd64", "linux/arm64"}
    exact(tested, platforms)
    exact(inspections["runtime"], platforms)
    for platform, result in tested.items():
        require(
            result["jarSha256"] == jar_sha
            and result["operationalImageRoot"] == result["retainedIndex"] == runtime
            and result["platformManifest"] == inspections["runtime"][platform]["digest"]
            and result["containerPlatformProperty"] == platform
            and result["selectedConfigArchitecture"] == platform.removeprefix("linux/"),
            "Runtime OCI proof does not bind both tested platforms to the retained JAR",
        )


def verify_candidate(api, ident, references, candidate_reference, work, vendor_dir, *, seal=None):
    identity(ident)
    candidate_ref = reference(candidate_reference)
    require(
        candidate_ref["id"] not in {reference(row)["id"] for row in references.values()},
        "Five-target candidate must have its own artifact service ID",
    )
    candidate = work / FIVE_TARGET_ROLE
    observed = download_role(
        api, ident if seal is None else seal, candidate_ref["id"], candidate_ref["digest"], FIVE_TARGET_ROLE, candidate
    )
    require(observed == candidate_ref, "Five-target candidate service identity differs")
    record = read_json(candidate / "candidate.json", 64 * 1024)
    require(
        isinstance(record, dict) and record.get("role") == FIVE_TARGET_ROLE,
        "Expected the distinct five-target candidate role",
    )
    exact(record, ("formatVersion", "role", "qualification"))
    require(
        type(record["formatVersion"]) is int and record["formatVersion"] == 1,
        "Unsupported five-target candidate format",
    )
    actual = verify_roles(api, ident, references, work, vendor_dir)
    require(
        canonical(record["qualification"]) == canonical(actual),
        "Five-target candidate differs from the verified native roles and Linux delivery",
    )
    verify_joined_payload(candidate, actual, work)
    return {"candidate": candidate_ref, "qualification": actual}


def seal_inputs(api, producer, seal):
    identity(producer)
    identity(seal)
    contextual = set(producer) - {"runId", "runAttempt"}
    require(
        producer["runId"] != seal["runId"] and all(producer[key] == seal[key] for key in contextual),
        "The seal must be a separate protected-main dispatch of the same version and source",
    )
    api.validate_run(producer, True)
    require_protected_source(api, seal)
    api.require_jobs(producer, {target_job(target) for target in TARGETS})
    return discover_roles(api, producer, FIVE_TARGET_ROLES)


def assemble_seal(api, producer, seal, work, output):
    refs = seal_inputs(api, producer, seal)
    vendor_dir = work / "vendor"
    fetch_posix_vendors(vendor_dir)
    return assemble_candidate(api, producer, refs, work, vendor_dir, output)


def check_seal(api, producer, seal, candidate_reference, work):
    refs = seal_inputs(api, producer, seal)
    api.require_jobs(seal, {SEAL_JOB})
    vendor_dir = work / "vendor"
    fetch_posix_vendors(vendor_dir)
    verified = verify_candidate(api, producer, refs, candidate_reference, work, vendor_dir, seal=seal)
    return {
        "formatVersion": 1,
        "role": FIVE_TARGET_QA_ROLE,
        "seal": seal,
        "producer": producer,
        "candidate": verified["candidate"],
        "qualificationSha256": sha_bytes(canonical(verified["qualification"])),
        "candidateSha256": sha_file(work / FIVE_TARGET_ROLE / "candidate.json"),
    }


def joined_payload(qualification, work):
    version = qualification["identity"]["version"]
    linux = work / LINUX_STAGE
    manifest = linux / (LINUX_STAGE + ".json")
    stage = read_json(manifest)
    require(
        sha_file(manifest) == qualification["linux"]["manifestSha256"], "Linux manifest changed after role verification"
    )
    rows = {row["path"]: row for row in stage["inventory"]}
    require(
        not {"candidate.json", LINUX_CHECKSUMS, manifest.name}.intersection(rows),
        "Linux stage collides with reserved candidate paths",
    )
    rows[manifest.name] = {"path": manifest.name, "size": manifest.stat().st_size, "sha256": sha_file(manifest)}
    rows[LINUX_CHECKSUMS] = {**rows.pop("assets/SHA256SUMS"), "path": LINUX_CHECKSUMS}
    additions = {}
    for target, result in qualification["targets"].items():
        for key in ("archive", "installer"):
            row = result[key]
            name = "assets/" + row["path"]
            require(name not in rows, f"Native asset collides with existing delivery path: {name}")
            rows[name] = {**row, "path": name}
            additions[name] = work / target_role(target) / row["path"]
    generated = {
        "assets/install.sh": candidate_bootstrap(version, qualification["targets"]),
        "assets/install.ps1": candidate_windows_bootstrap(version, qualification["targets"]),
    }
    for path, data in generated.items():
        require(path not in rows, f"Generated asset collides with existing delivery path: {path}")
        rows[path] = {"path": path, "size": len(data), "sha256": sha_bytes(data)}
    sums = asset_checksums(rows)
    generated["assets/SHA256SUMS"] = sums
    rows["assets/SHA256SUMS"] = {"path": "assets/SHA256SUMS", "size": len(sums), "sha256": sha_bytes(sums)}
    return rows, additions, generated


def verify_joined_payload(candidate, qualification, work):
    expected, _, _ = joined_payload(qualification, work)
    actual = {row["path"]: row for row in inventory(candidate, ("candidate.json",))}
    require(set(actual) == set(expected), "Missing or unexpected files in the joined Linux delivery and native assets")
    for name in sorted(expected):
        require(actual[name] == expected[name], f"Joined candidate bytes differ: {name}")


def assemble_candidate(api, ident, references, work, vendor_dir, output):
    require(
        not os.path.lexists(output) and not output.resolve().is_relative_to((work / LINUX_STAGE).resolve()),
        "Choose a new candidate directory outside the Linux delivery",
    )
    qualification = verify_roles(api, ident, references, work, vendor_dir)
    _, additions, generated = joined_payload(qualification, work)
    shutil.copytree(work / LINUX_STAGE, output)
    (output / "assets/SHA256SUMS").rename(output / LINUX_CHECKSUMS)
    for name, origin in additions.items():
        shutil.copyfile(origin, output / name)
    for name, data in generated.items():
        (output / name).write_bytes(data)
    verify_joined_payload(output, qualification, work)
    record = {"formatVersion": 1, "role": FIVE_TARGET_ROLE, "qualification": qualification}
    write_json(output / "candidate.json", record)
    return record


def candidate_bootstrap(version, targets):
    verified = {}
    for target, (_, platform) in SYSTEMS.items():
        values = {"platform": platform}
        for role, name in [("archive", "package"), ("installer", "helper")]:
            row = targets[target][role]
            values.update({name: row["path"], name + "_size": str(row["size"]), name + "_sha": row["sha256"][7:]})
        verified[target] = values
    return format_bootstrap(version, verified).encode()


def candidate_windows_bootstrap(version, targets):
    verified = {}
    for target in windows_bootstrap.MACHINES:
        record = targets[target]
        verified[target] = {}
        for name, role in (("Helper", "installer"), ("Archive", "archive")):
            entry = record[role]
            verified[target][name] = (entry["path"], entry["size"], digest(entry["sha256"])[7:])
    return windows_bootstrap.format_bootstrap(version, verified).encode("ascii")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="operation", required=True)
    stage = commands.add_parser("stage", help="Separate the retained JAR from the verified Linux delivery")
    stage.add_argument("--linux-stage", required=True, type=Path)
    stage.add_argument("--output", required=True, type=Path)
    stage.add_argument("--linux-id", required=True, type=int)
    stage.add_argument("--linux-digest", required=True)
    fetch = commands.add_parser("fetch-jar", help="Download and validate the small retained JAR for a native job")
    fetch.add_argument("--retained-id", required=True, type=int)
    fetch.add_argument("--retained-digest", required=True)
    fetch.add_argument("--linux-id", required=True, type=int)
    fetch.add_argument("--linux-digest", required=True)
    fetch.add_argument("--output", required=True, type=Path)
    verify = commands.add_parser("verify", help="Download and validate every required platform role")
    posix = commands.add_parser("inspect-posix", help="Independently download and inspect the POSIX roles")
    assemble = commands.add_parser(
        "assemble-seal", help="Assemble a five-target candidate from a finished producer run"
    )
    assemble.add_argument("--output", type=Path, required=True)
    check = commands.add_parser("check-seal", help="Reacquire and independently verify the sealed candidate")
    check.add_argument("--candidate-id", type=int, required=True)
    check.add_argument("--candidate-digest", required=True)
    for consumer in (fetch, verify, posix, assemble, check):
        consumer.add_argument("--repo", required=True)
        consumer.add_argument("--version", required=True)
        consumer.add_argument("--source", required=True)
        consumer.add_argument("--run-id", required=True, type=int)
        consumer.add_argument("--attempt", required=True, type=int)
    verify.add_argument("--roles", required=True, type=Path)
    verify.add_argument("--vendor-dir", required=True, type=Path)
    operation = verify.add_mutually_exclusive_group()
    operation.add_argument(
        "--candidate", type=Path, help="Exact artifact service reference for a five-target candidate"
    )
    operation.add_argument("--assemble", type=Path, help="Assemble a local candidate in a new directory")
    args = parser.parse_args()
    try:
        if args.operation == "stage":
            stage_jar(
                args.linux_stage,
                args.output,
                {"id": args.linux_id, "digest": "sha256:" + args.linux_digest.removeprefix("sha256:")},
            )
            return
        refs = read_json(args.roles, 64 * 1024) if args.operation == "verify" else None
        api = Github(args.repo, os.environ["GH_TOKEN"])
        ident = expected_identity(api, args.repo, args.version, args.source, args.run_id, args.attempt)
        if args.operation == "fetch-jar":
            jar_ref = {"id": args.retained_id, "digest": "sha256:" + args.retained_digest.removeprefix("sha256:")}
            linux_ref = {"id": args.linux_id, "digest": "sha256:" + args.linux_digest.removeprefix("sha256:")}
            print(canonical(fetch_retained_jar(api, ident, jar_ref, linux_ref, args.output)).decode())
            return
        with tempfile.TemporaryDirectory(prefix="gridgrind-target-roles-") as scratch:
            if args.operation in ("assemble-seal", "check-seal"):
                seal = expected_identity(
                    api,
                    args.repo,
                    args.version,
                    args.source,
                    int(os.environ["GITHUB_RUN_ID"]),
                    int(os.environ["GITHUB_RUN_ATTEMPT"]),
                )
                if args.operation == "assemble-seal":
                    result = assemble_seal(api, ident, seal, Path(scratch), args.output)
                else:
                    candidate_ref = {
                        "id": args.candidate_id,
                        "digest": "sha256:" + args.candidate_digest.removeprefix("sha256:"),
                    }
                    result = check_seal(api, ident, seal, candidate_ref, Path(scratch))
            elif args.operation == "inspect-posix":
                result = inspect_posix_roles(api, ident, Path(scratch))
            elif args.assemble is not None:
                result = assemble_candidate(api, ident, refs, Path(scratch), args.vendor_dir, args.assemble)
            elif args.candidate is None:
                result = verify_roles(api, ident, refs, Path(scratch), args.vendor_dir)
            else:
                result = verify_candidate(
                    api, ident, refs, read_json(args.candidate, 4096), Path(scratch), args.vendor_dir
                )
            print(canonical(result).decode())
    except (
        OSError,
        EOFError,
        KeyError,
        TypeError,
        ValueError,
        subprocess.SubprocessError,
        tarfile.TarError,
        zipfile.BadZipFile,
    ) as error:
        parser.exit(1, f"Target role preflight failed: {error}\n")


if __name__ == "__main__":
    main()
