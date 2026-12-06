# Releasing

The release workflow runs on explicit dispatches from protected `main`. Its workflow commit,
checkout and protected main head must agree. Both operations share one serialized concurrency
group. Run each dispatch after receiving authorization for that operation.
[Release workflow](../.github/workflows/release.yml)

## Prepare the delivery

Commit the intended product, documentation, dependency and legal inputs. When the release
version and date are authorized, move the reviewed Unreleased bullets into the exact
`## [X.Y.Z] - YYYY-MM-DD` changelog section. Leave the empty Unreleased section above it.
Preparation supplies `-Pversion=X.Y.Z` to the versioned build and verification tasks.

From the matching clean checkout, set the intended unpublished stable version and run the
authorized preparation.

```sh
repo=resoltico/GridGrind
version=X.Y.Z
source_commit=$(git rev-parse HEAD)
test "$source_commit" = "$(gh api "repos/$repo/branches/main" --jq .commit.sha)"
gh workflow run release.yml --repo "$repo" --ref main \
  -f operation=prepare -f version="$version" -f source_commit="$source_commit"
```

Preparation checks source and workflow identity before building. It refuses a dirty checkout,
unprotected or moved main, an existing version tag, and an existing release or draft.
[Preparation checks](../release_tooling/release_delivery.py)

The common producer runs the release-control tests, the deterministic Gradle build, bounded
active fuzzing and a bounded mutation control. It renders release notes with
`prepareReleaseNotes`. The `:cli:writeRuntimeComponentInventory` task records portable
component and legal facts and writes a separate build-local mapping to component files.
The producer verifies the JAR, both launcher archives and the pinned image contexts. BuildKit
assembles the AMD64 and ARM64 OCI images with provenance and SPDX SBOMs. Tests check the image
manifests, JAR bytes, legal material and corresponding source.
[Build and dependency inputs](DEVELOPER.md#toolchain-and-dependencies)

The preparation run retains the common assets and a small measured JAR artifact. Each native
producer verifies the JAR artifact, the linked common delivery and the attempt before packaging.
The target table selects the macOS and Linux roles. Its Windows rows are gated on clean desktop
qualification. A separate job joins the exact successful roles, and an independent job
reacquires and verifies the sealed delivery and role evidence within the same dispatch.
[Target table](../release_tooling/portable_targets.py) · [Windows desktop qualification](https://github.com/resoltico/GridGrind/issues/280)

Record `prepared-delivery-X.Y.Z-RUN-ATTEMPT` and `prepared-qa-X.Y.Z-RUN-ATTEMPT` from the
successful preparation run. These immutable Actions artifacts have seven-day retention.
Preparation uploads artifacts with read-only repository and package permissions. Publication
has its own authorized dispatch. See the [portable build guide](PORTABLE_BUILD.md) for the
native installer and workbook controls.

## Download and independently accept the delivery

Record the preparation run ID, its current attempt and both artifact IDs and SHA-256 service
digests from GitHub.

```sh
gh run list --repo "$repo" --workflow release.yml --branch main --commit "$source_commit"
gh api "repos/$repo/actions/runs/$candidate_run_id"
gh api --paginate "repos/$repo/actions/runs/$candidate_run_id/artifacts"
```

Set `candidate_run_id`, `candidate_run_attempt`, `candidate_id`, `candidate_digest`, `qa_id`
and `qa_digest` to those values. Service digests use `sha256:` followed by 64 lowercase
hexadecimal digits. Set `GH_TOKEN` to a credential that can read Actions artifacts and use a
new output directory.

```sh
python3 -B -m release_tooling.release_artifacts \
  --repo "$repo" --version "$version" --source "$source_commit" \
  --run-id "$candidate_run_id" --attempt "$candidate_run_attempt" \
  --candidate-id "$candidate_id" --candidate-digest "$candidate_digest" \
  --qa-id "$qa_id" --qa-digest "$qa_digest" --output reviewed-release
```

The downloader checks the successful workflow attempt, source, service IDs and digests, ZIP
bytes, candidate inventory, allowed targets and independent QA receipt. The output contains
`delivery/candidate.json`, the release assets, OCI archives and evidence. The
`qa/artifact-qa.json` receipt binds the measured qualification and inventory to the exact
delivery. The `prepared-review.json` record binds both artifacts and their inner hashes.
[Artifact verification](../release_tooling/release_artifacts.py)

Review the downloaded bytes, applicable contracts, platform results, actual test discovery and
failure controls. Use the downloaded `delivery/assets/gridgrind.jar` in independent runtime
checks and run controls from the trusted checkout. The workflow QA receipt establishes
preparation evidence. A separate reviewer records the conditions, results and limits for every
required native suite on every selected target before signing off.
[Native suite requirements](../release_tooling/release_targets.py)

### Native acceptance checklist

For each candidate, record the exact artifact digests, host conditions, commands, observed
results and remaining gaps. Use the following checklist for macOS ARM64, Linux x64 and Linux
ARM64. The evidence column describes the prepared 0.80.0 delivery at `fbb181966a51`.

| Required suite IDs | Evidence and gaps | What closes the gap |
| --- | --- | --- |
| A1, A2, A3, A4, A5, A6, A7 and A10 | Each ID has an open evidence gap on all three targets. The repository declares the IDs, but the release tooling and guidance give no per-ID case definitions for them. Hosted installer checks and the independent field lifecycle checks below therefore have no documented assignment to these IDs. | Establish a reviewed case list for each ID. Run every case on each selected target against the sealed bytes and retain its observed result. |
| A9 | Partial on all three targets. macOS ARM64 hosted checks compared installed, extracted and reference-JDK workbook execution. Linux x64 and Linux ARM64 hosted checks compared installed and direct workbook execution and exercised private-JVM denials. Independent macOS ARM64 and Docker Linux ARM64 checks also produced valid stream and event workbooks. There is no independent Linux x64 workbook result in this review, and the complete A9 case list and passing evidence remain open on every target. | Establish the complete workbook and runtime matrix, then verify every case independently for each target with the sealed JAR and respective launcher/runtime. For Linux x64, obtain a native independent execution record. |

- Match the installer and archive to the seal before running field controls. The 0.80.0
  independent macOS ARM64 and Linux ARM64 checks exercised install, command launch,
  identical reinstall, altered-archive refusal and removal.
- On Linux ARM64, record the locale for recipe materialization. The stock offline fixture
  rejected publication with no UTF-8 locale and passed with `LC_ALL=C.UTF-8`. Record results
  and refusals separately from a suite sign-off.
- Keep Windows out of the selected target set until clean desktop qualification. Both
  hosted exact-main kits were verified by service digest and inner manifest, and their
  manifests mark desktop checks pending.
- After a source fix, obtain authorization for a fresh preparation of the new protected
  main commit before using any candidate for publication.

[0.80.0 preparation run](https://github.com/resoltico/GridGrind/actions/runs/47605905145) ·
[Hosted Windows kits](https://github.com/resoltico/GridGrind/actions/runs/47605882418) ·
[Windows desktop qualification](https://github.com/resoltico/GridGrind/issues/280)

After all required checks pass, create `independent-acceptance.json` with these fields.

| Field | Value |
| --- | --- |
| `formatVersion`, `role` | `2` and `independent-acceptance` |
| `pairSha256`, `jarSha256` | Canonical pair digest from `prepared-review.json` and SHA-256 of the downloaded JAR |
| `status` | `PASS` when the independent evidence supports acceptance |
| `evidenceSha256` | SHA-256 of the retained independent QA evidence |
| `nativeSuites` | Object keyed by every selected target, with an array of its complete required suite IDs in sorted order |

Use `sha256:` digests in the review record. Record only suites supported by the independent
evidence. The validator checks the complete target and suite set, the pair and JAR binding and
the canonical acknowledgement digest. The acknowledgement is limited to 32 KiB.
[Acknowledgement contract](../release_tooling/release_candidate.py)

## Publish the accepted delivery

Generate dispatch inputs in the trusted checkout after validating the acknowledgement.

```sh
python3 -B - <<'PY'
import json
from pathlib import Path

from release_tooling.release_candidate import canonical, independent_acceptance, read_json, sha_bytes, sha_file

record = read_json(Path("reviewed-release/prepared-review.json"))
pair = record["pair"]
identity = pair["identity"]
acknowledgement = read_json(Path("independent-acceptance.json"))
ack_bytes = canonical(acknowledgement)
ack_sha = sha_bytes(ack_bytes)
jar_sha = sha_file(Path("reviewed-release/delivery/assets/gridgrind.jar"))
independent_acceptance(acknowledgement, ack_sha, record["pairSha256"], jar_sha, record["targets"])

inputs = {
    "operation": "publish-prepared",
    "version": identity["version"],
    "source_commit": identity["sourceCommit"],
    "candidate_run_id": str(identity["runId"]),
    "candidate_run_attempt": str(identity["runAttempt"]),
    "candidate_artifact_id": str(pair["delivery"]["id"]),
    "candidate_artifact_digest": pair["delivery"]["digest"],
    "candidate_manifest_sha256": pair["candidateSha256"],
    "qa_artifact_id": str(pair["qa"]["id"]),
    "qa_artifact_digest": pair["qa"]["digest"],
    "qa_receipt_sha256": pair["receiptSha256"],
    "reviewed_pair_sha256": record["pairSha256"],
    "independent_acceptance": ack_bytes.decode("utf-8"),
    "independent_acceptance_sha256": ack_sha,
}
Path("publish-inputs.json").write_text(json.dumps(inputs, indent=2) + "\n", encoding="utf-8")
PY
```

After receiving publication authorization, dispatch with that exact input file.

```sh
gh workflow run release.yml --repo "$repo" --ref main --json < publish-inputs.json
```

The publisher reacquires and validates the two artifacts, the acknowledgement and the
publication targets. It checks protected main, committed source and control inputs, owned
source bytes, OCI graphs and SBOMs before any tag, GitHub release, registry or retention
mutation. It transfers the reviewed bytes and uses a checksum-pinned client for OCI transfers.
[Publisher](../release_tooling/publish_prepared.py) · [Transfer tool pins](../release/transfer-tools.properties)

Publication creates or verifies the version tag, stages the exact assets and exposes a public
prerelease pending verification of anonymous source and portable asset downloads. It publishes
and verifies the source graph before the versioned runtime graph. After verification and
retention, it advances the runtime
`latest` tag and promotes the GitHub release to stable and latest.

GitHub and GHCR commit separately. If a failure leaves a prerelease or a partial registry
state, inspect the retained publication receipt and the remote bytes before retrying. Each
mutation is attempted once. Bounded read-only observations confirm the exact intended state
after delayed visibility or an uncertain acknowledgement. Contradictory or unconfirmed
state stops publication. Receipts capture the confirmed phase and bounded, redacted failure
details. The release-control tests exercise these cases in ordinary CI.

## Expiry, changes and retries

Use both artifact roles from the same successful preparation attempt. Missing, deleted or
expired artifacts refuse publication. A new preparation attempt needs new roles and independent
acceptance. Start a new preparation and review if main, its controls or product inputs change.

If a previous publication created a tag or draft, inspect that remote state first. Retry
publication with a new authorized `publish-prepared` dispatch bound to the same valid reviewed
pair. Matching draft or prerelease state can resume. Mismatched assets or registry roots cause
refusal. A matching stable release receives read-only verification.

## Container source delivery

The container runtime pins and Dockerfile select the same immutable Temurin JDK and Ubuntu
family for build, contributor and application images. APT verifies authenticated snapshot
indexes with the historical metadata expiry check disabled.
[Runtime pins](../release/container-runtime.properties) · [Dockerfile](../Dockerfile)

The delivery includes `gridgrind-X.Y.Z-sources.tar.gz` from the exact committed Git tree.
The workflow checks its source bytes and executable modes against the export rules. The
container source archive, manifest and checksums bind the matching Temurin source and build
archives and the installed Ubuntu binary and source versions for both image platforms. The
source collector verifies authenticated metadata and archive hashes.
[Git attributes](../.gitattributes) · [Source collector](../release_tooling/prepare_container_sources.py)

The JAR and launcher archives retain the repair capsule, its Maven identity, matching patched
and helper sources and mixed-license attribution. Parent-classpath provider classes retain
their publisher bytes. The workflow verifies source and legal material alongside the runtime's
resolved component inventory and SBOM.
[Repair capsule](../native-provider/README.md) · [Project notices](../PROJECT-NOTICE.md) · [Third-party notices](../NOTICE)

For byte comparisons, use the same source commit, version and pinned JDK identity. The workflow
prepares the authoritative JAR on Linux and compares those bytes with the JAR in each runtime
image. To verify a borrowed local image on its declared platform, use the explicit container
test form. The other accepted platform is `linux/amd64`.

```sh
./gradlew containerTest -PcontainerImage="$retained_local_image" -PcontainerPlatform=linux/arm64
```

The GitHub release includes the JAR, ZIP and TAR launchers, the selected portable assets, both
source archives, the container source manifest and the checksums. The data-only image
`ghcr.io/resoltico/gridgrind:X.Y.Z-sources` contains both source deliveries.

```sh
docker create --platform linux/amd64 --name gridgrind-sources ghcr.io/resoltico/gridgrind:X.Y.Z-sources /source-only
docker cp gridgrind-sources:/sources/. ./container-sources
docker rm gridgrind-sources
cd container-sources
sha256sum --check gridgrind-container-sources-X.Y.Z.sha256
```

The container source checksum file covers its archive and manifest. Check the owned source
archive against the release's `SHA256SUMS`. On macOS, use `shasum -a 256 -c <checksum-file>`.
Source acquisition checks expected sizes and working space. Individual public assets stay
below 2 GiB. Failed preparation preserves diagnostics.

## Registry retention

The pruner retains the five newest stable semantic-version roots and their source tags.
Protected subject or fallback metadata and unassociated tagged roots can keep older graphs
and extend storage retention. The pruner checks graph hashes and fresh package state before
deleting only owned retirement candidates. It preserves unrelated untagged records and
tolerates already absent retired nodes. Incomplete protected graphs block deletion.
Coordinate concurrent external referrer updates with pruning. The standalone command
defaults to dry-run.
[Container pruner](../release_tooling/prune_container_versions.py)
