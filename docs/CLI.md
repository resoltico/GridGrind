# Command-line interface

GridGrind accepts an explicit command. Running it without arguments displays overview help.
Only the commands and options below are accepted. As the first argument, `--help` and
`-h` select `help`, and `--version` selects `version`. After a command, place `--help`
or `-h` in an option position to show that command's usage. An option that takes a value
still requires its value before another option. Structured output identifies these commands with
`"command": "help"` or `"command": "version"`.

    gridgrind run --request <path|-> --grant <path> [--response <path>] [--execution-root <dir>] [--temp-root <dir>] [--secrets-provider <dir>] [--pretty]
    gridgrind doctor --request <path|-> [--grant <path>] [--response <path>] [--execution-root <dir>] [--temp-root <dir>] [--secrets-provider <dir>] [--pretty]
    gridgrind catalog [search <text> | show <group>:<id>] [--response <path>] [--pretty]
    gridgrind schema request|grant|response [--response <path>] [--pretty]
    gridgrind recipe list [--response <path>] [--pretty]
    gridgrind recipe show <ID> [--details] [--response <path>] [--pretty]
    gridgrind recipe match <text> [--response <path>] [--pretty]
    gridgrind recipe materialize <ID> --workspace <new-directory> [--pretty]
    gridgrind template request [--response <path>] [--pretty]
    gridgrind template grant [--for <request-path>] [--response <path>] [--pretty]
    gridgrind help [overview|protocol|guidance|command] [--format text|structured] [--response <path>] [--pretty]
    gridgrind version [--format text|structured] [--response <path>] [--pretty]
    gridgrind license [--format text|structured] [--response <path>] [--pretty]

Commands and options are separate arguments. Quote search text containing spaces. Recipe IDs
use the uppercase IDs from recipe list. Duplicate, unknown or command-inapplicable options fail.
The `INVALID_ARGUMENTS` resolution describes the applicable correction. For example, a file
request with `--execution-root` tells you to remove it, while a stdin request without one asks
you to provide it.
The format option is restricted to help, version and license; other commands already produce
JSON. Pretty changes JSON indentation. Use `--response` with a filename in an existing parent
or leave it out to write to stdout. For `run`, `doctor`, and `template grant --for`, read early
refusals from stdout. Argument and startup failures, prechecks, and request read or decode
failures before usable workbook fragments leave the response file untouched. Invalid arguments
are refused without reading stdin. Commands that do not read a request, including `template grant`
without `--for`, can deliver refusals for other arguments to a valid response path. Refusals of
the response argument itself go to stdout. Spell a filename such as `--help` or `-h` with a directory prefix
such as `./-h` so it is read as a path. A filesystem root or a reserved Windows device name is
refused before output. An explicit `--temp-root` also needs an existing directory. GridGrind
refuses to recreate either directory if it disappears before use. If `run` cannot reserve its
response file, it writes an `INVALID_ARGUMENTS` problem to stdout and exits 2 before running the
workbook plan. Choose a new response path or remove the previous response file before retrying.
Failures writing an already prepared response payload use the
[output fallback](#output-and-diagnostics).

## Windows shells

Windows path checks reserve the bare console device names `CONIN$` and `CONOUT$`.
A name such as `CONOUT$.json` has an extension and is allowed. Legacy DOS devices such
as `NUL` and `CON` also reserve the corresponding names with extensions.

In Windows PowerShell 5.1, use UTF-8 request and response files instead of pipes or `>`;
`Out-File` and `>` write UTF-16 by default. Set `$OutputEncoding` to UTF-8 when passing text
through native-command pipes. PowerShell 7 defaults to UTF-8. A UTF-16 request is refused with
an encoding hint. Use `--response` for a new result file.

## Request paths and authority

A request path establishes its containing directory as the execution root. A request read from
stdin uses --request - and requires an explicit --execution-root; that option cannot accompany
a file request. Use a response path distinct from the normalized paths for the request, grant,
secrets-provider directory, execution root and scratch parent. For `template grant --for`,
keep the draft path distinct from the named request file. Run, doctor and template grant
also check file inputs and the SAVE_AS destination in independently decoded request fragments.
Those paths resolve
from the request's execution root. A required file in the secrets-provider directory also
needs its own path. A collision reports `INVALID_ARGUMENTS` on stdout and leaves the
colliding path untouched. Once intake binds a source, persistence target, authored formula
environment or step, the CLI checks the known paths and uses a distinct response file for the
result, including a refusal for another malformed part of the request. A run requires an explicit grant. The grant template is fail-closed unless `--for` names a request file. Review a derived draft
before use; [grant and secret-provider guidance](GRANTS_AND_SECRETS.md) explains its fields.
Doctor reports required authority and can perform static diagnosis without a grant. The
`DIRECT_SELF_REFERENCE` warning identifies a parsed inline `SET_CELL` formula that directly
references its own cell, including containing ranges, whole rows and columns, and explicit
qualifiers for the same worksheet. A formula such as `SUM(A1,Rate)` in A1 still warns about
its direct A1 reference. The check leaves defined names, targets computed by `INDIRECT` or
`OFFSET`, and 3D ranges spanning worksheets unresolved. Structured table references are
outside the static check and can prevent it from inspecting the entire formula. For example,
`SUM(A1,Table1[Amount])` in A1 can produce no warning. Workbook execution validates formula
syntax against the workbook.
For an operation or target authority denial,
`VALIDATE_STEP` identifies the authored step, operation and target in a run or
doctor response. Supply a request file when the plan or grant needs a standard-input payload.
A request document read from stdin consumes that invocation's only stdin channel. A plan that
needs the channel for a payload is refused before the CLI reads the grant. Grant-only payload
conflicts are checked after authority parsing.

The grant filename is a host path to a regular file. Symlinks to regular files are supported.
Relative `readableResources` FILE paths and
`publicationAuthority` SAVE_AS paths inside that authority document resolve from the process
working directory, not from the grant file or request directory. Use absolute authority paths
or include the workspace prefix. See the [worked path example](QUICK_START.md).

## Recipe materialization

Asset-backed recipes require recipe materialize into a new workspace. The command publishes
the request and declared assets together. It does not execute the workbook plan. Materialization
emits the request on stdout and does not accept a separate response path.

Workspace publication atomically creates a complete directory and rejects a concurrent existing
entry. Supported local Linux/macOS filesystems must provide the qualified no-clobber primitive.
Windows qualification builds use a retained local NTFS directory handle for staging and publication.
Unqualified providers fail before publication. The parent directory and ancestors must remain trusted
and stable during materialization. The executable JAR and launcher scripts enable the native
access required for directory publication. Use `--enable-native-access=ALL-UNNAMED` for a custom
classpath launch. On Linux and macOS, a modular launch grants `dev.erst.gridgrind.cli`
native access for recipe and response file publication. On Windows, grant native access to
both `dev.erst.gridgrind.cli` for command-line handling and `dev.erst.gridgrind.engine` for
native workbook and recipe file operations.
On Linux and macOS, workspace publication requires UTF-8 native filename encoding and losslessly representable
paths. Use a UTF-8 locale; the managed Temurin environment already supplies it. Unqualified
encodings and OS paths that cannot round-trip through UTF-8 fail before publication.

Recipe show emits the executable plan by default. With --details it emits the recipe descriptor,
including portability, intent tags and the exact request profile; it does not execute the plan.

## Output and diagnostics

Detected console-write failures, including broken pipes, cause a nonzero process exit.
Transport failure does not undo workbook publication that already completed; inspect the
destination before retrying a run whose response could not be delivered.

The standalone process owns native logging. Stdout or the response file carries one primary
payload. Stderr can contain compact JSON lines: core progress events for a verbose journal,
transport notices (`reason` and `wroteTo`), and native diagnostics with
`type: "NATIVE_DIAGNOSTIC"`, a component (`POI`, `XML`, `SECURITY`, `NATIVE` or `LOGGING`),
a standard severity in `level`, and an optional bounded `exceptionType`. Native diagnostics
contain no log messages, exception messages, stacks or document snippets. They do not determine
the workbook outcome. Native and logging-status events share a limit of 32 per invocation;
one additional `NATIVE_DIAGNOSTIC_LIMIT` frame reports `limit: 32` if more events occur.
Complete stderr frames are serialized through the invocation's diagnostic channel.
The JVM may also print non-JSON notices to stderr, including `Picked up JAVA_TOOL_OPTIONS`
and `NOTE: Picked up JDK_JAVA_OPTIONS`.
Consumers of diagnostic frames should skip lines that are not JSON objects. In the packaged
launcher, set `LOG4J_LEVEL` to change the native logging threshold.

Run results admitted for execution have `FAILED` status when host work fails. An
`INTERNAL_ERROR` cause includes `exceptionType` and the innermost GridGrind `frame`
(`class#method`). Exception messages and workbook content are suppressed even when a
failure originates in a component that also rejects invalid inputs. `HEAP_EXHAUSTED`
recommends `EVENT_READ` for inspection or a larger JVM heap. For a packaged launcher, set
`JDK_JAVA_OPTIONS` to a JVM heap option such as `-Xmx2g` in the environment of the process that
starts GridGrind. In PowerShell, use `$env:JDK_JAVA_OPTIONS = '-Xmx2g'` before running
`gridgrind`. Formula evaluation stack
exhaustion reports `FORMULA_EVALUATION_LIMIT`. The request parser refuses more than 128 nested JSON
containers with `INVALID_JSON`.

The default native logging threshold is WARN. Set `-Dlog4j2.level=INFO`, `DEBUG`, `TRACE` or
`ALL` for more metadata; `LOG4J_LEVEL` is the environment equivalent. JVM settings take
precedence over the environment, and aliases within either source must agree. ERROR, FATAL
and OFF thresholds refuse because they would hide required diagnostics. Other Log4j routing,
provider, status and context settings, classpath logging property files, and unqualified provider
metadata refuse before native initialization with `INVALID_ARGUMENTS`; values are never echoed.
Programmatic `App`, `GridGrindCli` and engine use preserve the embedding application's logging
policy. Their caller owns diagnostic routing.
