# Quick start

On Windows, extract the matching portable zip, then run `bin\gridgrind.cmd` inside the
extracted `gridgrind-<version>` directory. From that directory, add its `bin` folder to the
current PowerShell session's PATH:

```powershell
$env:Path = "$(Join-Path $PWD bin);$env:Path"
```

The [portable installer](PORTABLE_INSTALL.md) is an alternative. On macOS and Linux, follow
that guide to install a bundled-Java package. Then run `gridgrind` by name:

    gridgrind help

To run the same examples from a checkout, use the [pinned contributor JDK](DEVELOPER.md#toolchain-and-dependencies)
and the checked-in Gradle wrapper:

    ./gradlew :cli:shadowJar
    java -jar cli/build/libs/gridgrind.jar help

Use `java -jar cli/build/libs/gridgrind.jar` in place of `gridgrind` for the checkout commands.

For recipe materialization on Linux or macOS, use a UTF-8 locale. Check the encoding with
`locale charmap`. On Ubuntu 26.04, `export LC_ALL=C.UTF-8` selects a UTF-8 locale. See the
[CLI filename requirements](CLI.md).

Materialize a published recipe into a new workspace:

    gridgrind recipe materialize BUDGET --workspace budget-workspace
    gridgrind template grant --for budget-workspace/budget-request.json --response budget-workspace/grant.json
    gridgrind recipe show BUDGET --details

Review the derived [grant and secret-provider settings](GRANTS_AND_SECRETS.md), especially the
snapshot byte budget, paths and publication target. `template grant` without `--for` emits a
fail-closed grant that authorizes no operations.
Then diagnose and execute:

    gridgrind doctor --request budget-workspace/budget-request.json --grant budget-workspace/grant.json
    gridgrind run --request budget-workspace/budget-request.json --grant budget-workspace/grant.json --response budget-workspace/result.json

Request-owned relative paths resolve from the request file's directory. Host response/grant
filenames resolve from the process working directory. Relative FILE read-authority and SAVE_AS
publication-authority paths inside the grant also use that process directory. For the BUDGET
commands above, the request's `generated-workbooks/gridgrind-budget.xlsx` refers to
`budget-workspace/generated-workbooks/gridgrind-budget.xlsx` from the shell's working directory;
use that latter path or its absolute equivalent in `publicationAuthority.path`. The grant file's
own directory does not establish an authority root. Stdin requires an explicit request root:

    gridgrind run --request - --execution-root budget-workspace --grant budget-workspace/grant.json < budget-workspace/budget-request.json

The request document and STANDARD_INPUT payloads cannot consume the same stream. Response
publication creates a new file. Before rerunning the example, choose a fresh `--response` path
or remove `budget-workspace/result.json`. The request also needs publication authority for any
existing workbook the rerun is intended to replace.

## Portable installation

The portable packages for Apple Silicon macOS and native Linux x64 and ARM64 bundle
Java. Use the [portable install guide](PORTABLE_INSTALL.md) to choose the matching
installer and archive, run `gridgrind` by name, or remove it offline. The guide also
covers the Windows installer alternative.

## Container

Published versions are at `ghcr.io/resoltico/gridgrind:X.Y.Z`; use an explicit version for
reproducible runs. The current release workflow supplies matching container sources under
`X.Y.Z-sources` and in the [GitHub release](https://github.com/resoltico/GridGrind/releases).
The source tag is a data-only image; see [source retrieval](RELEASING.md#container-source-delivery).

The application and contributor images support AMD64 and 64-bit ARM, including
[Raspberry Pi](DEVELOPER.md#raspberry-pi). Build the local image and mount the caller-owned
workspace at its identical absolute path.
This keeps absolute grant paths valid inside the container. Match the host uid/gid so output
files remain caller-owned:

    ./gradlew :cli:shadowJar
    stage="$(mktemp -d)"
    material="$(python3 -B -m release_tooling.stage_container cli/build/libs/gridgrind.jar "$stage/runtime")"
    docker buildx build --load -t gridgrind-local \
      --build-arg "GRIDGRIND_VERSION=${material%% *}" \
      --build-arg "GRIDGRIND_JAR_SHA256=${material#* }" "$stage/runtime"
    rm -r "$stage"
    workspace="$(pwd)"
    docker run --rm --user "$(id -u):$(id -g)" -v "$workspace:$workspace" -w "$workspace" gridgrind-local help

For a prepared request and grant in the mounted directory:

    docker run --rm --user "$(id -u):$(id -g)" -v "$workspace:$workspace" -w "$workspace" gridgrind-local run --request budget-workspace/budget-request.json --grant budget-workspace/grant.json --response budget-workspace/container-result.json

## Minimal plan

This complete plan can be inspected by doctor without publication:

```json
{
  "protocolVersion": 1,
  "source": {
    "type": "NEW"
  },
  "persistence": {
    "type": "NONE"
  },
  "steps": [
    {
      "stepId": "ensure-budget",
      "target": {
        "type": "SHEET_BY_NAME",
        "name": "Budget"
      },
      "action": {
        "type": "ENSURE_SHEET"
      }
    }
  ]
}
```

Use [catalog search/show and schemas](CLI.md) for exact supported shapes, the
[generated reference](reference/README.md) for operation metadata, and the
[execution model](EXECUTION_MODEL.md) for authority and failure semantics.
