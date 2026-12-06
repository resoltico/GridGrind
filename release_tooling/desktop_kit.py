"""Download a desktop kit by its exact upload receipt from the current CI run."""

import argparse
import os
import tempfile
import time
from pathlib import Path

from release_tooling.release_candidate import (
    ArtifactNotVisible,
    CandidateError,
    Github,
    digest,
    extract_zip,
    positive,
    require,
)

# GitHub can acknowledge upload before the artifact is visible to listing and download.
# https://github.com/actions/download-artifact/issues/505
# Removal check: https://github.com/resoltico/GridGrind/issues/291
READ_DELAYS = (0, 1, 2, 4, 8, 15)


def find_uploaded_artifact(api, run_id, artifact_id):
    for page in range(1, 21):
        observed = api.get(f"/actions/runs/{run_id}/artifacts?per_page=100&page={page}")
        rows = observed.get("artifacts") if isinstance(observed, dict) else None
        require(isinstance(rows, list) and all(isinstance(row, dict) for row in rows), "Invalid artifact service list")
        matches = [row for row in rows if type(row.get("id")) is int and row["id"] == artifact_id]
        require(len(matches) <= 1, "Artifact service returned duplicate identities")
        if matches:
            return matches[0]
        if len(rows) < 100:
            return None
    raise CandidateError("Artifact pagination exceeds bound")


def download_kit(api, run_id, artifact_id, upload_digest, output):
    positive(run_id)
    positive(artifact_id)
    expected_digest = digest("sha256:" + upload_digest.removeprefix("sha256:"))
    require(not os.path.lexists(output), "Choose a new desktop kit download directory")
    with tempfile.TemporaryDirectory(prefix="gridgrind-kit-download-", dir=output.parent) as work:
        archive = Path(work) / "kit.zip"
        extracted = Path(work) / "verified"
        for delay in READ_DELAYS:
            if delay:
                time.sleep(delay)
            record = find_uploaded_artifact(api, run_id, artifact_id)
            if record is None:
                continue
            run = record.get("workflow_run")
            require(
                isinstance(run, dict) and type(run.get("id")) is int and run["id"] == run_id,
                "The uploaded artifact belongs to another run",
            )
            require(record.get("digest") == expected_digest, "Artifact service digest differs from the upload receipt")
            require(record.get("expired") is False, "The uploaded artifact has expired")
            try:
                api.download(artifact_id, archive, expected_digest)
            except ArtifactNotVisible:
                continue
            extract_zip(archive, extracted, expected_digest)
            require(not os.path.lexists(output), "The desktop kit download directory became occupied")
            extracted.rename(output)
            return
    raise CandidateError(f"Desktop kit artifact {artifact_id} was not visible within the read retry budget")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo", required=True)
    parser.add_argument("--run-id", type=int, required=True)
    parser.add_argument("--artifact-id", type=int, required=True)
    parser.add_argument("--digest", required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    api = Github(args.repo, os.environ["GH_TOKEN"])
    try:
        download_kit(api, args.run_id, args.artifact_id, args.digest, args.output)
    except (OSError, ValueError) as error:
        parser.exit(1, f"Desktop kit download failed: {error}\n")


if __name__ == "__main__":
    main()
