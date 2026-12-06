# Releasing

[Release](../.github/workflows/release.yml) is a dispatch-only workflow on protected `main`.
`prepare` builds and checks an untagged source commit; `publish-prepared` publishes an explicitly
reviewed immutable artifact pair. Tags do not trigger a build or publication. Release controls,
source and the protected main head must be the same commit. All releases share one serialized
workflow concurrency group.

## Prepare the source and candidate

Commit the intended product, documentation, dependency and legal inputs before preparation.
Move the reviewed Unreleased bullets into one exact `## [X.Y.Z] - YYYY-MM-DD` changelog section,
leaving an empty Unreleased section above it. Release notes come from that section. Documentation-only
changes do not need release-note bullets. Local builds use `0.0.0-dev`; preparation supplies
`-Pversion=X.Y.Z` to the declared build, archive and verification tasks.

From the matching clean checkout, set the intended numeric stable version and dispatch:

```sh
repo=resoltico/GridGrind
version=X.Y.Z # Replace with the intended unpublished numeric version.
source_commit=$(git rev-parse HEAD)
test "$source_commit" = "$(gh api "repos/$repo/branches/main" --jq .commit.sha)"
gh workflow run release.yml --repo "$repo" --ref main \
  -f operation=prepare -f version="$version" -f source_commit="$source_commit"
```

The workflow refuses a dirty checkout, another source/workflow commit, unprotected or moved
main, an existing version tag, or an existing release/draft. It checks identity before expensive
work. Its preparation and QA jobs have read-only publication permissions.

`Prepare candidate` runs release-control tests, the deterministic check/build graph, a bounded
active fuzz run and a bounded real mutation control. `prepareReleaseNotes` validates and writes
the dated changelog section in the same deterministic Gradle graph before assembly. It derives
the resolved component inventory
with `:cli:writeRuntimeComponentInventory`: `cli/build/runtime-component-inventory.json` contains
portable component/legal facts; `cli/build/runtime-component-files.json` maps build-local files
and is not a retained public inventory. Exact versions and checksums remain in the
[authoritative pins](DEVELOPER.md#toolchain-and-dependencies).

Preparation verifies the versioned JAR and both launcher archives produced by the check
graph. The staged application context contains the exact retained JAR, committed Dockerfile,
runtime pins and legal files. Its inputs are verified before BuildKit assembles AMD64 and ARM64
OCI images with provenance and SPDX SBOMs. Tests check the selected platform manifests, extract
and hash their application JAR, and verify legal bytes and source correspondence. The contributor
image uses its source-context target independently. The explicit borrowed-image form is:

    ./gradlew containerTest -PcontainerImage=<retained-local-image> -PcontainerPlatform=linux/arm64

`containerPlatform` also accepts `linux/amd64` and requires a supplied image. This form verifies
the selected JVM architecture using the borrowed image without invoking the application JAR producer.

The Linux stage retains its verified application and OCI artifacts under a separate Actions role.
It also uploads the measured JAR and retained-stage record as a two-file artifact. The macOS job
authenticates its exact service ID and digest, verifies its link to the Linux role and its producing
job in the same attempt, and compares the two roles' JAR and Linux manifest digests before packaging.
The Apple Silicon macOS 15 job authenticates that stage by exact artifact ID, digest and attempt,
then builds with its retained JAR, compares the transported CLI with the pinned full JDK and
executes native installer controls. The final seal requires both stages and binds the portable
archive, installer, vendor receipt and native evidence to that same JAR.

Only completed checks permit sealing and uploading `delivery-X.Y.Z-RUN-ATTEMPT`. The separate
`Bind candidate QA receipt` job on a fresh macOS 15 ARM64 runner downloads that exact service
artifact ID, verifies the ZIP and payload, qualifies the downloaded installer, then uploads `artifact-qa-X.Y.Z-RUN-ATTEMPT`. Both use immutable service artifacts
with seven-day retention. They are CI candidates visible to authenticated artifact readers;
preparation creates no public tag, release or registry image. Failure diagnostics are separate
from the two publication roles.

## Qualify a local Apple Silicon portable candidate

Use a native Apple Silicon Mac with the [release tooling Python version](../pyproject.toml). Use the retained executable JAR and
its trusted SHA-256 from the owning release evidence. Supply the original vendor JRE archive,
`.json` and `.sha256.txt` assets named in [the coordinated runtime pins](../release/container-runtime.properties).
The directory given to `build` must be new. Use a separate candidate directory even when the
retained JAR identifies an existing release or sealed candidate.

```sh
python3 -B -m release_tooling.portable_macos build --version "$version" \
  --jar "$retained_jar" --jar-sha256 "$retained_sha256" \
  --vendor-dir "$vendor_assets" --output "$local_candidate"
shasum -a 256 "$local_candidate/portable-candidate.json"
python3 -B -m release_tooling.portable_macos verify --version "$version" \
  --jar "$retained_jar" --jar-sha256 "$retained_sha256" \
  --vendor-dir "$vendor_assets" --output "$local_candidate" \
  --receipt-sha256 "$trusted_receipt_sha256"
python3 -B -m unittest discover -s release_tooling/tests -p test_portable_macos.py -v
python3 -B -m release_tooling.qualify_portable_macos --candidate "$local_candidate" \
  --receipt-sha256 "$trusted_receipt_sha256" --jdk-home "$approved_full_jdk_home" --evidence "$new_evidence_dir"
```

Keep the receipt hash independently of the files being transported. Verification checks the
matching installer, exact archive and inner JAR, reconstructed inventory and vendor signature.
Runtime qualification compares the installed launcher with the full approved JDK using the same
JAR and synthetic workbooks, and retains JVM argument traces for both denial settings. Record the
source tree, macOS build, filesystem and download path with the check results.

Hosted preparation qualifies the macOS 15 ARM64 baseline and tests a matching saved mode-0644
installer after command-line transfer on a fresh runner. Independent acceptance uses the exact
downloaded delivery to check the archive, installer and retained JAR again. Browser quarantine
and enterprise policy behavior are separate from the documented command-line route. Publication
verifies the anonymously fetched installer and archive before stable exposure.

Both hosted macOS checks also exercise the exact published v0.79.0 installer and archive. They
install it in a fresh home, activate the candidate, verify an idempotent reinstall, and reactivate
v0.79.0 before removing the installation twice without either archive. The lifecycle receipt
binds the tested selector and JAR identities to the candidate receipt.

The release maintainer reviews the pinned runtime and its security updates. Updating the bundled
JRE requires a new candidate even when the application JAR is identical. The existing Temurin
source and build archives correspond to the same pinned upstream source and build commits as
the macOS JRE. The macOS vendor metadata and qualification receipt identify those commits, and
the runtime bundle retains its legal files and vendor signatures.

## Download and independently accept the pair

Wait for the entire preparation run to succeed. Record its run ID, current attempt, and both
artifact IDs and service digests from GitHub, not merely artifact names:

    gh run list --repo "$repo" --workflow release.yml --branch main --commit "$source_commit"
    gh api "repos/$repo/actions/runs/$candidate_run_id"
    gh api --paginate "repos/$repo/actions/runs/$candidate_run_id/artifacts"

Set `candidate_run_id`, `candidate_run_attempt`, `delivery_id`, `delivery_digest`, `qa_id` and
`qa_digest` to the reviewed service values. Digests use `sha256:` followed by 64 lowercase hex
digits. With a credential in `GH_TOKEN` that can read Actions artifacts, use the trusted checkout's
helper and a destination that does not exist:

```sh
python3 -B -m release_tooling.release_pair download \
  --repo "$repo" --version "$version" --source "$source_commit" \
  --run-id "$candidate_run_id" --attempt "$candidate_run_attempt" \
  --delivery-id "$delivery_id" --delivery-digest "$delivery_digest" \
  --qa-id "$qa_id" --qa-digest "$qa_digest" --output reviewed-release
```

[The pair validator](../release_tooling/release_pair.py) verifies the workflow, branch, source, successful
jobs, current attempt, exact role IDs/digests, service ZIP bytes, candidate inventory and QA
binding. `reviewed-release/delivery/` holds `candidate.json`, release assets, OCI archives and
check evidence. `reviewed-release/qa/artifact-qa.json` binds that candidate to the delivery
service artifact. `reviewed-release/reviewed-pair.json` binds both roles and their inner hashes.
Never execute scripts supplied by downloaded payloads; use controls from the reviewed checkout.

Independently review the downloaded contents, applicable changed contracts, platform behavior,
actual test discovery and required failure controls. Use **that downloaded**
`delivery/assets/gridgrind.jar` for any additional runtime acceptance. Record what was exercised,
its outcomes and remaining limits in retained review evidence. The automated artifact receipt
binds earlier CI checks; it does not replace independent acceptance.

After the applicable review passes, the reviewer creates `independent-acceptance.json` using the
exact [acknowledgement contract](../release_tooling/release_candidate.py):

| Field | Meaning |
| --- | --- |
| `formatVersion`, `role` | `1` and `independent-acceptance` |
| `pairSha256`, `jarSha256` | The reviewed canonical pair and downloaded JAR |
| `status` | `PASS`, supported by the independent review evidence |
| `evidenceSha256` | SHA-256 of the retained independent QA evidence |

The acknowledgement is bounded to 32 KiB. Its shape, canonical digest and pair/JAR binding are
checked automatically; those checks cannot establish that the declared independent work happened.
The reviewer owns the evidence behind PASS. This is an explicit dispatcher acknowledgement,
not a manual GitHub environment gate or an automatic publisher trigger.

## Publish exactly the accepted delivery

Generate dispatch inputs from the verified pair and the completed acknowledgement. Run this
read-only preparation in the trusted checkout; it validates the acknowledgement before writing
`publish-inputs.json`:

```sh
python3 - <<'PY'
import json
from pathlib import Path
from release_tooling.release_candidate import canonical, independent_acceptance, read_json, sha_bytes, sha_file
record = read_json(Path('reviewed-release/reviewed-pair.json'))
pair = record['pair']
identity = pair['identity']
ack = read_json(Path('independent-acceptance.json'))
ack_sha = sha_bytes(canonical(ack))
jar_sha = sha_file(Path('reviewed-release/delivery/assets/gridgrind.jar'))
independent_acceptance(ack, ack_sha, record['pairSha256'], jar_sha)
inputs = {
    'operation': 'publish-prepared', 'version': identity['version'],
    'source_commit': identity['sourceCommit'],
    'candidate_run_id': str(identity['runId']),
    'candidate_run_attempt': str(identity['runAttempt']),
    'delivery_artifact_id': str(pair['delivery']['id']),
    'delivery_artifact_digest': pair['delivery']['digest'],
    'candidate_manifest_sha256': pair['candidateSha256'],
    'qa_artifact_id': str(pair['qa']['id']), 'qa_artifact_digest': pair['qa']['digest'],
    'qa_receipt_sha256': pair['receiptSha256'], 'reviewed_pair_sha256': record['pairSha256'],
    'independent_acceptance': canonical(ack).decode('utf-8'),
    'independent_acceptance_sha256': ack_sha,
}
Path('publish-inputs.json').write_text(json.dumps(inputs, indent=2) + '\n', encoding='utf-8')
PY
gh workflow run release.yml --repo "$repo" --ref main --json < publish-inputs.json
```

The [publisher](../release_tooling/publish_prepared.py) downloads and verifies the pair again. It checks
current protected-main controls, all committed input hashes, owned source bytes, OCI graphs,
SBOMs and the independent acknowledgement before any tag, release, registry or retention mutation.
It does not rebuild the product, regenerate sources, rerun the preparation suites or execute
artifact-supplied code. The installed OCI transfer client is checksum-pinned in
[transfer-tools.properties](../release/transfer-tools.properties).

Publication creates or verifies the version tag, stages the exact assets, then exposes a non-latest
public prerelease with source assets. Anonymous source retrieval must match the reviewed bytes.
The data-only source image is published and checked before the versioned runtime graph. After
runtime/source verification and conservative retention, the publisher advances `latest` and
promotes the GitHub release to stable/latest. There is no atomic transaction across GitHub and
GHCR. A failure can leave an inspectable prerelease or partial registry state; it does not establish
a completed stable release. Publication receipts and diagnostics are retained separately.

Each mutation is attempted once. Bounded read-only observations confirm the exact intended state
after delayed visibility or an uncertain acknowledgement, including a command that failed after
applying its change. Contradictory identities or content refuse immediately; unconfirmed state
stops publication. Receipts distinguish a failed acknowledgement from a state confirmed by
observation and retain bounded, redacted API or command diagnostics. Unexpected code errors
remain failures. The release-control regression suite runs in ordinary CI without publishing.

## Expiry, changes and retries

Missing, deleted or expired artifacts refuse publication. The seven-day candidate retention is
not an indefinite recovery store. A new preparation attempt needs both fresh artifact roles and
fresh independent acceptance; roles or acknowledgements cannot be mixed across attempts. A
partial failed-job rerun cannot substitute an older delivery into a newer QA attempt. Use a full
preparation attempt when replacing an unaccepted candidate.

Moved main, changed controls or changed product inputs require a complete new preparation and
review. If publication already created a tag or release/draft, inspect that state: preparation
refuses to treat it as a new untagged version. Do not retag or overwrite public assets to bypass
that refusal. A publication retry is a new `publish-prepared` dispatch naming the same still-valid
reviewed pair. Exact matching draft/prerelease state can resume; mismatched assets or registry
roots refuse. An already matching stable release receives read-only verification rather than
replacement. Inspect ambiguous network failures before retrying; publication mutations are not
blindly repeated.

## Container source delivery

[Runtime pins](../release/container-runtime.properties) and the [Dockerfile](../Dockerfile) own one
immutable Temurin JDK/Ubuntu 26.04 family for build, contributor and application images. Fixed
Ubuntu snapshot indexes remain authenticated; only historical metadata expiry checks are disabled.

Every delivery includes `gridgrind-X.Y.Z-sources.tar.gz`, created from the exact committed Git tree
before a tag exists and checked against its exported source bytes and executable modes.
[Git attributes](../.gitattributes) select the export and text representations, excluding agent
metadata while retaining the application, helper, repair, build and installation inputs. It is separate
from `gridgrind-container-sources-X.Y.Z.tar.gz` and its manifest/checksums, which bind matching
Temurin source/build inputs and installed Ubuntu binary/source versions for both image platforms.
The [source collector](../release_tooling/prepare_container_sources.py) verifies authenticated source
metadata and archive hashes; it does not claim to rebuild upstream vendor/OS binaries.

The JAR and launcher archives retain the [repair capsule](../native-provider/README.md), its Maven
identity, matching patched/helper sources and mixed-license attribution. Parent-classpath provider
classes retain their publisher bytes. Runtime SBOM checks include the capsule and the actual
resolved components; source/legal content is inspected separately from component identification.

For byte comparisons, use the same source commit, version, and pinned JDK identity. The release
workflow prepares the authoritative JAR on Linux and compares those bytes with the JAR in each
application image.

The GitHub release offers the JAR, ZIP/TAR launchers, owned source archive, container source archive,
source manifest/checksums and `SHA256SUMS`. The data-only source image at
`ghcr.io/resoltico/gridgrind:X.Y.Z-sources` contains both source deliveries:

    docker create --platform linux/amd64 --name gridgrind-sources ghcr.io/resoltico/gridgrind:X.Y.Z-sources /source-only
    docker cp gridgrind-sources:/sources/. ./container-sources
    docker rm gridgrind-sources
    cd container-sources
    sha256sum --check gridgrind-container-sources-X.Y.Z.sha256

The container-source checksum file covers that archive and manifest. Verify the owned project
archive against the release's `SHA256SUMS` as well. On macOS, `shasum -a 256 -c <checksum-file>`
provides the checksum-checking command.

[Project licensing](../PROJECT-NOTICE.md) and [third-party notices](../NOTICE) describe the scopes.
Source acquisition checks expected sizes and space; individual public release assets stay below
2 GiB. The collector's free-space estimate covers source copies and scratch, not an overall disk
quota. Failed preparation retains diagnostics and refuses an occupied output directory.

## Retention

[The pruner](../release_tooling/prune_container_versions.py) retains the five newest stable semantic-version
roots and matching source tags. Protected subject/fallback metadata and unassociated tagged roots
can retain older graphs indefinitely. This is not a five-graph or physical-storage bound, and it
does not guarantee a merge with concurrent external referrer updates. The pruner verifies graph
hashes and fresh package state before deletion; its standalone default is dry-run. Missing retired
nodes and unrelated untagged records remain untouched, while incomplete protected graphs block
deletion.
