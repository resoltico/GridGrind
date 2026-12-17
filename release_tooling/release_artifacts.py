"""Acquire immutable artifacts and bind a prepared delivery to its independent verification."""

import argparse
import datetime
import os
import zipfile
from pathlib import Path

from release_tooling.release_candidate import (
    ASSEMBLE_JOB,
    COMMIT,
    LINUX_JOB,
    LINUX_STAGE,
    QA_JOB,
    VERSION,
    canonical,
    digest,
    exact,
    extract_zip,
    identity,
    positive,
    read_json,
    require,
    reviewed_pair,
    role_name,
    service_artifact,
    sha_bytes,
    sha_file,
    write_json,
)


def expected_identity(api, repo, version, source, run, attempt):
    require(COMMIT.fullmatch(source) and VERSION.fullmatch(version), "Invalid source/version before API reads")
    positive(run)
    positive(attempt)
    wf = api.get("/actions/workflows/release.yml")
    commit = api.get("/git/commits/" + source)
    require(commit.get("sha") == source, "Git service returned another source object")
    date = commit.get("committer", {}).get("date")
    require(isinstance(date, str), "Missing source commit epoch")
    epoch = int(datetime.datetime.fromisoformat(date.replace("Z", "+00:00")).timestamp())
    return identity(
        {
            "repository": repo,
            "version": version,
            "sourceCommit": source,
            "epoch": epoch,
            "workflowId": wf["id"],
            "workflowPath": wf["path"],
            "workflowCommit": source,
            "runId": run,
            "runAttempt": attempt,
        }
    )


def download_role(api, ident, identifier, expected_digest, role, output, *, expected_files=None):
    metadata = api.artifact(identifier)
    service = service_artifact(metadata, role_name(role, ident), ident)
    require(service["id"] == identifier, "Artifact service returned another identifier")
    if expected_digest is not None:
        require(service["digest"] == digest(expected_digest), "Reviewed artifact service digest changed")
    archive = Path(output).with_suffix(".zip")
    api.download(identifier, archive, service["digest"])
    extract_zip(archive, output, service["digest"], expected_files=expected_files)
    return service


def download_prepared(api, ident, candidate_id, candidate_digest, qa_id, qa_digest, output):
    from release_tooling.portable_targets import validate_publication_targets
    from release_tooling.release_targets import PREPARED_QA_ROLE, PREPARED_ROLE, read_prepared

    jobs = api.validate_run(ident, True)
    candidate_ident = jobs[ASSEMBLE_JOB]
    qa_ident = jobs[QA_JOB]
    require(
        all(job["runAttempt"] <= candidate_ident["runAttempt"] for name, job in jobs.items() if name != QA_JOB)
        and candidate_ident["runAttempt"] <= qa_ident["runAttempt"],
        "Prepared delivery or QA predates its verified inputs",
    )
    require(candidate_id != qa_id, "Prepared candidate and independent QA must be different artifacts")
    output = Path(output)
    require(not output.exists(), "Prepared delivery destination must be absent")
    output.mkdir(parents=True)
    delivery = output / "delivery"
    candidate_service = download_role(api, candidate_ident, candidate_id, candidate_digest, PREPARED_ROLE, delivery)
    sealed = read_prepared(delivery)
    qualification = sealed["qualification"]
    require(qualification["identity"] == candidate_ident, "Prepared delivery source or attempt differs")
    targets = validate_publication_targets(qualification["targets"])
    qa = output / "qa"
    receipt_service = download_role(
        api, qa_ident, qa_id, qa_digest, PREPARED_QA_ROLE, qa, expected_files={"artifact-qa.json"}
    )
    receipt_path = qa / "artifact-qa.json"
    receipt = read_json(receipt_path, 64 * 1024)
    expected = {
        "formatVersion": 2,
        "role": PREPARED_QA_ROLE,
        "identity": qa_ident,
        "candidate": candidate_service,
        "qualificationSha256": sha_bytes(canonical(qualification)),
        "inventorySha256": sealed["inventorySha256"],
        "candidateSha256": sha_file(delivery / "candidate.json"),
    }
    require(canonical(receipt) == canonical(expected), "Independent QA binds different prepared bytes or observations")
    pair = reviewed_pair(ident, candidate_service, expected["candidateSha256"], receipt_service, sha_file(receipt_path))
    record = {"pair": pair, "pairSha256": sha_bytes(canonical(pair)), "targets": targets}
    manifest_path = delivery / (LINUX_STAGE + ".json")
    require(sha_file(manifest_path) == qualification["linux"]["manifestSha256"], "Linux stage manifest changed")
    manifest = read_json(manifest_path)
    exact(manifest["oci"], ("source", "runtime"))
    require(manifest["identity"] == jobs[LINUX_JOB], "Linux stage source or attempt differs")
    jar = delivery / "assets/gridgrind.jar"
    require(sha_file(jar) == qualification["jarSha256"], "Prepared JAR differs from the native roles")
    write_json(output / "prepared-review.json", record)
    return record, manifest


def main():
    from release_tooling.release_candidate import Github

    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("repo", "version", "source", "candidate-digest", "qa-digest"):
        parser.add_argument("--" + name, required=True)
    for name in ("run-id", "attempt", "candidate-id", "qa-id"):
        parser.add_argument("--" + name, type=int, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    try:
        api = Github(args.repo, os.environ["GH_TOKEN"])
        ident = expected_identity(api, args.repo, args.version, args.source, args.run_id, args.attempt)
        record, _ = download_prepared(
            api, ident, args.candidate_id, args.candidate_digest, args.qa_id, args.qa_digest, args.output
        )
        print(canonical(record).decode())
    except (OSError, KeyError, TypeError, ValueError, zipfile.BadZipFile) as error:
        parser.exit(1, f"Could not verify prepared release artifacts: {error}\n")


if __name__ == "__main__":
    main()
