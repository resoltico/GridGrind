# GridGrind

GridGrind is a Java 27 engine for structured `.xlsx` automation. Write a workbook plan
in JSON or with the Java API, grant the operations it may perform, and inspect its
results, assertion outcomes and publication evidence.

## Install or try GridGrind

Public releases provide a runnable JAR and bundled-Java packages for Apple Silicon
macOS, Linux x64 and Linux ARM64. Windows x64 and ARM64 packages are available as
desktop qualification kits.
[Public releases](https://github.com/resoltico/GridGrind/releases/latest) · [Install GridGrind](docs/PORTABLE_INSTALL.md) · [Windows qualification](docs/PORTABLE_BUILD.md#windows-desktop-qualification-kit)

Try the latest stable release with Docker. The image tag comes from the published release tag.

```sh
release_url="$(curl -fsSL -o /dev/null -w '%{url_effective}' https://github.com/resoltico/GridGrind/releases/latest)" &&
  release_tag="${release_url##*/}" &&
  docker run --rm "ghcr.io/resoltico/gridgrind:${release_tag#v}" help
```

## Build from source

Set `JAVA_HOME` and `PATH` to the pinned Eclipse Temurin 27 JDK and run the checked-in
Gradle wrapper. [Development setup](docs/DEVELOPER.md#toolchain-and-dependencies)
lists the exact inputs.

    ./gradlew :cli:shadowJar
    java -jar cli/build/jars/shadowJar/gridgrind.jar help

A minimal plan for this checkout creates a worksheet in memory.

```json
{
  "protocolVersion": 2,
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

Save the plan as `request.json`. Draft a grant and review its resources, operations, targets
and publication authority before running the plan. Save the draft to a new file.

```sh
java -jar cli/build/jars/shadowJar/gridgrind.jar template grant --for request.json --response grant.json
java -jar cli/build/jars/shadowJar/gridgrind.jar run --request request.json --grant grant.json
```

The CLI requires a grant for `run` even with `persistence.type` set to `NONE`.
See [Quick start](docs/QUICK_START.md) for a recipe that publishes a workbook.

## Choose an integration

Execution consumes the same canonical plan and explicit host grant. See the
[toolchain pins](docs/DEVELOPER.md#toolchain-and-dependencies) when supplying Java.

| Path | Authoring | Execution and outputs | Runtime/components |
| --- | --- | --- | --- |
| JSON with the CLI | Recipes or a request document shaped by the schemas and catalog | Diagnose with `doctor`. Execute with `run` and inspect results, assertions and publication evidence. | Runnable JAR with the pinned Java 27 runtime, or a portable package with Java included |
| Java authoring | Typed `GridGrindPlan`, selectors and values | Produce a `WorkbookPlan` with optional JSON serialization | Java 27 and core, with the JSON module for exchange formats |
| Java embedding | Canonical `WorkbookPlan`, explicit execution authority and host-owned inputs | Execute or diagnose the plan. The host owns streams and logging. | Java 27, engine and its packaged native provider |
| Container CLI | The same JSON requests, grants and commands | The same CLI contract, with explicitly mounted work and scratch directories | Docker on AMD64 or 64-bit ARM; JDK included |

`FULL_XSSF` supports the full workbook model. `EVENT_READ` reads workbook and worksheet
summaries. `STREAMING_WRITE` supports append-oriented plans for new workbooks.
Some streaming plans need a full workbook view. See the [execution modes](docs/EXECUTION_MODEL.md#execution)
and [Raspberry Pi development](docs/DEVELOPER.md#raspberry-pi).

## Contracts

Requests, grants and responses use the integer `protocolVersion` 2 in this checkout.
Use protocol documents generated for the executable you run. The JSON contract omits
absent optional values and identifies variants with `type` or `status`.

- [CLI](docs/CLI.md)
- [Execution, authority and publication](docs/EXECUTION_MODEL.md)
- [Architecture](docs/ARCHITECTURE.md)
- [Java API](docs/JAVA_API.md)
- [Generated protocol reference](docs/reference/README.md)
- [POI parity and scope](docs/POI_PARITY.md)
- [Limits](docs/LIMITATIONS.md) and [problems](docs/ERRORS.md)
- [Development](docs/DEVELOPER.md), [fuzzing](docs/FUZZING.md), [releasing](docs/RELEASING.md)

Original GridGrind code and documentation use [AGPL-3.0-only](LICENSE). See
[licensing, source and contribution terms](PROJECT-NOTICE.md) and the
[commercial licensing status](LICENSE-COMMERCIAL.md). [NOTICE](NOTICE) and retained component
license texts describe third-party material; [PATENTS.md](PATENTS.md) describes patent notices.
