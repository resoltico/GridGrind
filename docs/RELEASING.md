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
authorized preparation. Arrange access to the hosts listed under
[POSIX native acceptance cases](#posix-native-acceptance-cases) before dispatching. Perform
independent acceptance on the sealed delivery produced by preparation.

```sh
repo=resoltico/GridGrind
version=X.Y.Z
source_commit=$(git rev-parse HEAD)
test "$source_commit" = "$(gh api "repos/$repo/branches/main" --jq .commit.sha)" &&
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
producer verifies the JAR artifact, the linked common delivery and their producer attempt before packaging.
The target table selects the macOS and Linux publication roles. Preparation also builds the
gated Windows kits from the retained release JAR and version and uploads them separately for
clean desktop qualification. A separate job joins the exact successful publication roles, and an independent job
reacquires and verifies the sealed delivery and role evidence within the same workflow run.
[Target table](../release_tooling/portable_targets.py) · [Windows desktop qualification](https://github.com/resoltico/GridGrind/issues/280)

Record `prepared-delivery-X.Y.Z-RUN-ATTEMPT` and `prepared-qa-X.Y.Z-RUN-ATTEMPT` from the
successful preparation run. In each name, `ATTEMPT` is the attempt of the job that produced the
artifact. These immutable Actions artifacts have seven-day retention.
Preparation uploads artifacts with read-only repository and package permissions. Publication
has its own authorized dispatch. See the [portable build guide](PORTABLE_BUILD.md) for the
native installer and workbook controls.

## Download and independently accept the delivery

Record the preparation run ID, its current attempt and both artifact IDs and SHA-256 service
digests from GitHub.

```sh
gh run list --repo "$repo" --workflow release.yml --branch main --commit "$source_commit"
gh api "repos/$repo/actions/runs/$candidate_run_id"
gh api --paginate "repos/$repo/actions/runs/$candidate_run_id/jobs?filter=all"
gh api --paginate "repos/$repo/actions/runs/$candidate_run_id/artifacts"
```

Set `candidate_run_attempt` to the run's current `run_attempt`. The latest execution of each
required job must have succeeded. Select the artifacts from those executions of
**Assemble prepared delivery** and **Independently verify prepared delivery**. Set
`candidate_id`, `candidate_digest`, `qa_id` and `qa_digest` to those artifacts' IDs and digests.
Service digests use `sha256:` followed by 64 lowercase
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
required native suite on every selected target before signing off. Reuse the prepared delivery
through this review and the publication dispatch.
[Native suite requirements](../release_tooling/release_targets.py)

### POSIX native acceptance cases

The [validator](../release_tooling/release_candidate.py) requires A1–A7, A9 and A10 for
each selected POSIX target.
Record each candidate's source, run and attempt, artifact digests, host conditions, commands,
observed outcomes and gaps separately from the workflow QA receipt. Credit interruption
recovery only when signal delivery and the expected retry outcome are observed. Record missed
windows separately. Bind any acknowledgement to the exact candidate reviewed.

| Suite | Cases on macOS ARM64, Linux x64 and Linux ARM64 | Governing contract and controls |
| --- | --- | --- |
| A1 | Record OS release and build, native machine and process architecture, filesystem and account identity. Use the qualified macOS 15/APFS and native Ubuntu 26.04/ext4 host baselines. Run the controls without elevated privileges. | [Target table](../release_tooling/portable_targets.py), [host validator](../release_tooling/release_targets.py) |
| A2 | Independently match the candidate archive, installer and JAR to the seal and verify the bundled runtime against its vendor pins. For the Linux bootstrap, use a curl fixture that supplies the sealed bytes at the expected GitHub URLs. Adapt the [Linux ARM64 Docker fixture](../scripts/tests/qualify_linux_tmpfs.sh) on native Linux x64. Test altered bytes at the pinned length, a truncated archive and an archive mispaired with a different installer. Verify the expected refusal cause and confirm that installation state and the command are unchanged in each case. On each target, acquire the exact sealed bytes over [command-line HTTPS](PORTABLE_INSTALL.md#macos-and-linux) from an existing authorized trusted staging origin, then run `install --archive`. A private trusted POSIX origin is sufficient. Record origin, trust and digest, and distinguish fixture results from staged HTTPS and sealed-byte results. | [Acquisition and intake rules](DISTRIBUTION_THREAT_MODEL.md#actors-and-trust-boundaries), [build and bootstrap controls](PORTABLE_BUILD.md) |
| A3 | Install to default and quoted custom paths with account-owned roots. Check that the selected generation is complete, the command points to it and unrelated bin entries survive. Refuse an unsupported prior layout before writes. Preserve an occupied command and retry with the same data root and a free bin. Refuse unsafe locations before publishing installation state or the command. Verify a clean refusal at a separate mount root when neither workspace can rename into it, and successful installation in a writable child directory on that volume. An occupied or unsafe location may leave empty directories. | [Install layout](PORTABLE_INSTALL.md), [ownership rules](DISTRIBUTION_THREAT_MODEL.md#actors-and-trust-boundaries) |
| A4 | Check PATH guidance on fresh install, identical reinstall and saved activation recovery when the command is missing or shadowed. Check that no hint appears when the intended command resolves first, and that profiles are untouched. Apply the hint in the applicable fresh shell and run the installed command by path and by name. Check version, argument and exit propagation, and the actual bundled JVM and retained JAR used. | [Launch and PATH behavior](PORTABLE_INSTALL.md#macos-and-linux), [native runtime checks](PORTABLE_BUILD.md) |
| A5 | Reinstall the exact candidate and compare the active selector before and after. For the same-version conflict and three-generation retention controls, use separately built trusted archives and matching pinned installers with the [native lifecycle fixture pattern](../release/installer/lifecycle_unix_test.go). Refuse contradictory bytes for an installed version and compare the active selector before and after the refusal. Install a third valid generation and check that only the active and previous generations are kept. Record fixture results separately from checks using the sealed candidate. | [Update and retention rules](PORTABLE_INSTALL.md#update-and-remove) |
| A6 | Deliver an interruption at each bootstrap workspace origin and verify recovery after first-record publication. Preserve unproved bootstrap remnants and staging entries, and refuse a replacement at a recorded path. Separately interrupt an update before activation and verify the previous command remains usable. Retry a recorded operation and exercise two installers targeting the same state or command. | [Activation and recovery rules](DISTRIBUTION_THREAT_MODEL.md#actors-and-trust-boundaries), [native installer tests](../release/installer) |
| A7 | Uninstall offline with the installer, invoke the installer a second time and verify the explicit absence result. Deliver an interruption during recorded removal and verify the explicit resumed result. Check that uninstall removes only owned entries and leaves unrelated files untouched. | [Removal contract](PORTABLE_INSTALL.md#update-and-remove), [native lifecycle controls](PORTABLE_BUILD.md) |
| A9 | Run the installed and direct workbook cases on each native target. Verify recipe materialization under UTF-8 and refusal under an incompatible filename encoding where applicable. Check streaming XLSX output and event-mode reads as separate cases. Record private-JVM paths, required native-access and final-field controls, and the workbook results. | [Workbook controls](../release_tooling/portable_workbook_evidence.py), [JVM controls](../release_tooling/native_acceptance.py), [CLI filename requirements](CLI.md) |
| A10 | Reacquire the sealed delivery and QA receipt by exact artifact IDs and digests. Check that the independently tested archive, installer and JAR match the seal, verify the runtime and corresponding-source records and retain the evidence digest for the acknowledgement. | [Artifact verifier](../release_tooling/release_artifacts.py), [common input requirements](PORTABLE_BUILD.md#common-inputs) |

Preserve Windows gating until [clean desktop qualification](https://github.com/resoltico/GridGrind/issues/280)
is complete. After a source fix, obtain authorization for a fresh preparation from the new
protected main commit before using the candidate for publication.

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

After a runner cancellation or transient download failure, rerun the affected job in the same
preparation run. GitHub reruns that job and its dependents. GridGrind checks the source
and revalidates the artifacts retained by successful producers, including their original
attempts, service digests and payload bindings.

```sh
gh run rerun "$candidate_run_id" --repo "$repo" --job "$job_id"
```

Use `--failed` to retry all failed jobs together. For a missing or expired artifact, rerun
its producer to regenerate it and its dependents. Publication requires the latest run attempt to succeed
and independent acceptance bound to its reviewed pair. Start a new preparation and review
if main, its controls or product inputs change.

If the local review download is interrupted, retry it with the same artifact IDs and digests
and a fresh output directory.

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
