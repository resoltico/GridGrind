# Changelog

Earlier release history through `0.68.0` is archived in [CHANGELOG_ARCHIVE.md](CHANGELOG_ARCHIVE.md).

## [Unreleased]

## [0.82.0] - 2026-12-20

### Action required

- Update requests, grants and envelope readers to wire revision 2. Add the required `protocolVersion` field to grant documents.
- Use `REJECT` for new destinations and `REPLACE_EXISTING` for checked `SAVE_AS` replacement. Supply an approved SHA-256 for any replacement, including `OVERWRITE`.
- Use `EVALUATE_ALL` or distinct `EVALUATE_TARGETS` for strict evaluation. Handle `targetFailures`. Remove `REQUIRE_EVALUATION` and `PARTIAL` from clients.
- Read `STORED_VALUE` for formula-cache facts and `VALUE` for fresh formula values. Use `EXPECT_STORED_CELL_VALUE` to assert the stored result.
- Update assertion consumers for occurrence indices, observation views, `NOT_RUN` outcomes and `INCOMPLETE` evidence. Saved-workbook host assertions observe the verified staged workbook.
- Resolve invalid workbook-local chart bindings before saving. Save As rebinds chart names proved to refer to the current workbook.
- Review affected references before structural edits. GridGrind refuses sheet and row or column edits when a reference or package relationship has unknown impact.
- Clear or move arrays before inserting rows that would move or split them. Clear a multi-cell group before editing its members. Reads, calculation and publication refuse incomplete arrays.
- Adjust or unmerge ranges before structural edits that would partially move or overwrite them.
- Clear dependent formulas, rules, names, charts, pivots or document links before deleting their source name or table.
- Repair malformed package relationship declarations, including duplicate IDs and invalid targets or modes, before opening.
- Repair invalid or duplicate content-type declarations before opening.
- Repair missing, ambiguous or invalid package workbook roots before opening.
- Repair worksheet hyperlinks whose explicit relationship ID has no matching hyperlink relationship before opening in full mode.
- Repair missing or duplicate workbook sheets sections, incompatible relationship roles or part types, duplicate sheet IDs or names, shared sheet parts, and missing sheet relationships.
- Repair malformed worksheet roots or missing or duplicate worksheet data sections before requesting summaries, and invalid or conflicting coordinates before opening in full mode.
- Repair duplicate or missing shared formula masters and invalid shared members before opening the workbook in full mode.

### Changes

- Pin approved input snapshots in file grants. A source digest mismatch refuses the run before publication.
- Publish scalar-only NEW append plans with bounded verification of worksheet structure and typed cell values. Admission reports whether a full workbook view is required.
- Inspect pivot refresh intent, cache records and occupied report cells.
- Inspect persisted row visibility separately from autofilter criteria.

### Fixed

- Workbook summaries fall back to the first sheet for any stored active tab outside the workbook's sheet indices.
- EVENT_READ summaries match full reads for implicit coordinates, sheet selection and protection defaults, and exclude extension payloads from worksheet metadata.
- Formula observations leave caches untouched. Final calculation clears invalidated caches and evaluates supported targets according to policy.
- Numeric display and temporal readback use the applicable format section and workbook calendar. The fictitious 1900 leap day has no Gregorian date display.
- Validation health reports missing and cyclic references, warns about unassessed external references and preserves quoted text.
- Sheet copies bind worksheet formulas, rule formulas and local names to their copied tables.
- Copy and rename keep shared formula members in sync through calculation. Row edits expand affected groups before applying coordinate changes.
- Moving an entire array updates live membership so writes can use its vacated cells.
- Incomplete-array diagnostics identify the array master and affected member and explain workbook repair.
- Workbook open reports malformed array and shared formula ranges with worksheet and field evidence.
- Worksheet edits preserve the inferred address of cells whose source address was omitted.
- Journal targets reflect the stored sheet and resolved cells or objects used by the operation. Empty matches have no target entries.
- Streaming append matches the stored worksheet spelling with the same case and Unicode rules as full workbook execution.
- Authored charts and their copies follow final source values. Imported chart caches are preserved on Save As.
- Sheet renames rewrite supported references, including document hyperlinks. Row and column insertion and deletion adjust references to following coordinates, including blank cells.
- Scoped defined-name queries, assertions and mutations resolve the exact stored spelling or a unique case-insensitive match.
- Structural shifts remove displaced hyperlink anchors and their unused relationships.

### Contributors

- Ruff checks use 0.17.8.
- Use `cli/build/jars/shadowJar/gridgrind.jar` for standalone checkout and qualification runs. JAR tasks own separate output directories.
- Rerun failed release preparation jobs to reuse verified artifacts from successful jobs in the same run. See the [release guide](docs/RELEASING.md).

## [0.81.0] - 2026-12-16

### Action required

- Replace `targetAuthority.type=SELECTED_SHEETS` with `WORKBOOK_WIDE` in grant files.
- Update catalog and response readers for the removed `effectFootprint` and execution evidence `footprint` fields, respectively.
- Remove unknown operation IDs from grant files; the grant reader now refuses them.
- Choose another name when creating or renaming a worksheet to `History`. Existing sheets named `History` can still be read and edited.
- Update strict response readers for the journal `authority` phase and omitted summary timing and default calculation policy fields. Accept `AUTHORITY` in progress readers.
- Update strict response readers for `HEAP_EXHAUSTED`, `FORMULA_EVALUATION_LIMIT`, `DESTINATION_BUSY`, and `DESTINATION_UNAVAILABLE`.
- Allow `DIRECT_SELF_REFERENCE` in strict warning readers and `exceptionType` and `frame` in sanitized internal causes.
- Accept `requiredAuthority` in strict doctor report readers.
- Reduce request JSON nesting to at most 128 containers.
- Read early refusals from stdout for `run`, `doctor`, and `template grant --for`. These commands use the response file after checking it against usable decoded workbook fragments.
- Update callers to read `run` response reservation refusals from stdout as `INVALID_ARGUMENTS` with exit 2. The workbook plan never starts on those refusals.
- Give `--response` a separate path from command inputs, workbook destinations, and provider files, including for grant drafts. Collisions report `INVALID_ARGUMENTS` on stdout.
- Allow `SECRET_TRAILING_LINE_BREAK` in strict doctor warning readers. Encrypted-source password refusals also identify a trailing line break by secret ID.
- Choose another Windows path if a workbook component is named `CONIN$` or `CONOUT$`. Names with extensions such as `CONOUT$.json` are allowed.
- Create the response file's parent and any explicit `--temp-root` directory before passing them to GridGrind.
- Use a directory prefix such as `./-h` for a response file named `-h`. The CLI now treats bare `-h` after `--response` as a missing value.

### Changes

- Derive reviewable grants with `template grant --for`; doctor reports required authority and recipe details list secret IDs. See [grants and secrets](docs/GRANTS_AND_SECRETS.md).
- Formula and raw formula text accept one leading `=` and store the remaining OOXML body. A second leading `=` reports `INVALID_FORMULA`.
- Doctor warns about direct self-references in inline `SET_CELL` formulas, including ranges and formulas with names. Structured table references can suppress it. See [CLI scope](docs/CLI.md).
- On Windows, the CLI recovers Unicode arguments from the process command line when the Java launcher narrows them to the ANSI code page.
- Apache POI 6.0.1 changes displayed values for fractions, percentages, `mmm` month names, elapsed times, and General formats with literal text.
- Container images use the authenticated Ubuntu package snapshot dated 2026-12-16.
- The file hyperlink health example uses a relative checklist path so its generated request is the same on Windows and Unix.
- Use `--help` or `-h` after a command to show its usage. Help stacks labels above their descriptions in narrow terminals.

### Fixed

- Unreadable secret-provider directories and required files report `IO_ERROR` and identify which failed. See [grants and secrets](docs/GRANTS_AND_SECRETS.md).
- Windows paths accept ordinary names containing `~` and explain refusals involving NTFS 8.3 short names.
- The protocol catalog reports the same authored media budget and civil date limits as request validation.
- The CLI refuses filesystem roots and Windows device names as response paths. Refusals about `--response`, including `--response=...`, go to stdout without creating a file.
- CLI argument refusals give a correction for the specific failure, such as removing a duplicate option or an execution root supplied with a file request.
- Existing or concurrently claimed recipe workspaces report `INVALID_ARGUMENTS` instead of an internal failure.
- The Windows response writer classifies an existing response file as a destination collision and preserves its contents.
- UTF-16 requests identify PowerShell encoding, noninteger protocol versions name integer 1, long inline text fails early, and trailing-dot paths explain Windows stripping.
- File grants match canonical NTFS parents and ASCII case differences even in names with non-ASCII text. Denials show request and grant spellings.
- Grant derivation and doctor report the request field when a path escapes the execution root. Grant derivation writes a draft only for contained paths.
- Draft grants include the PKCS#12 file and its snapshot budget when a request signs its output.
- Invalid grant member and entry shapes report what the grant schema expects at the identified location.
- Malformed workbook packages, empty sources and ZIP expansion refusals report declared workbook problems; heap and formula stack exhaustion have resource guidance.
- Failures after run admission return `FAILED`. Snapshot-budget errors name the source, observed size and budget; long formula diagnostics end at a grapheme boundary.
- A `--secrets-provider` file is an invalid argument for run and doctor.
- Authored chart series carry explicit default fills, and line chart series carry line colours, so viewers without a workbook theme can render them.
- Chart sources resolve Unicode defined names case-insensitively and prefer the name scoped to the current sheet.
- Literal `_xHHHH_` sequences survive save and reopen in cell text and comments, including across rich-text runs, and display as authored in chart titles.
- GridGrind holds destination locks through publication to prevent concurrent writers from overwriting a stale snapshot. Busy writers report `NOT_ATTEMPTED` and can retry.
- Refused workbook renames report `NOT_PUBLISHED` and remove private staging. Ambiguous commit errors can leave a private workbook sibling for inspection.
- POSIX rename errors reported only as localized text return `UNCERTAIN`. Inspect the destination before retrying.
- Large value-only range writes avoid formula-origin bookkeeping for cells without formulas.
- Installers report a missing or unreadable archive before checking the installation directories.

### Security

- Unexpected CLI failures omit exception messages from structured diagnostics to prevent disclosure of paths, credentials, or request content.

### Contributors

- The local gate checks fuzz and reference-tooling Java with PMD and Error Prone, including NullAway in JSpecify-marked scopes.
- Workflow lint validates local action metadata, and the contributor-container check runs for changes to its shared test harness.
- Run the ordinary `:json:test` suite on Windows. The JSON test worker enables native access for NTFS authoring tests.
- Public CLI tests check the declared problem code and reason for documented workbook request limits.
- The Windows argument recovery test counts candidate checks, so gate load no longer affects its search bound.
- Run the full release-tooling Python suite on Linux. Windows discovery reports why host-specific fixtures are skipped.
- Windows installer and sealed workbook checks use junctions or hard links on standard accounts. File-symlink checks require permission to create them.
- WSL installer shell tests suppress login banners in their test-owned home directories.
- Windows source resolver tests run host-neutral cases independently of the POSIX symlink fixtures.
- Run Gradle tasks that write artifacts sequentially within each checkout.
- The publication race gate verifies source and output digests and persisted writes, and requires 50 pairs with one publication and one refusal within 100 attempts.
- Contributors need Go 1.27.5 for installer work; the Gradle wrapper uses 9.9.4, and pinned Maven and Go dependencies are updated.
- Mutation reports use PIT 1.31.0 and local Unix-domain sockets.
- Ruff checks use 0.17.7.
- Contributor and release tooling uses Docker 29.10.2, BuildKit 0.35.2, regctl 0.12.0, and updated devcontainer and workflow pins.
- The contributor devcontainer includes a generated feature lock for frozen builds.
- CI reuses pinned container build layers to reduce reliance on Ubuntu snapshot downloads. Docker suites accept `-PcontainerBuildCache=DIR` as described in the [developer guide](docs/DEVELOPER.md).

## [0.80.0] - 2026-12-07

- Before upgrading a v0.79.0 macOS install, remove it with that release's installer and `--uninstall`. The new installer refuses the old state. See the [install guide](docs/PORTABLE_INSTALL.md).
- This release publishes portable packages for Apple Silicon macOS and Linux x64 and ARM64. Windows packages await [desktop qualification](https://github.com/resoltico/GridGrind/issues/280).
- Refusals for unsupported installation records identify the data directory, name the recorded command when readable, and give update or removal instructions.
- Update strict response readers for `VALIDATE_STEP`, which identifies the step, operation and target when run or doctor reports an operation or target authority denial.
- Use `install --archive FILE` and `uninstall`. Pass absolute physical paths for `--data-dir` and `--bin-dir`. The installer reports linked components and the physical path to use.
- If neither the data parent nor the bin directory can stage a first install on the data volume, use a writable child directory on that volume as `--data-dir`.
- Portable install state lives in a data directory apart from the command. Windows adds the command directory to the user PATH and removes its own entry during uninstall.
- Linux x64 and ARM64 portable packages bundle Temurin Java 27 and use the same install, update and removal commands as macOS.
- Installers verify archives in private staging, refuse unowned files and switch the active version atomically. Repeating install or uninstall recovers interrupted staging.
- The installer updates state from the preceding published release for its target. Updates retain the active and previous versions. See the [install guide](docs/PORTABLE_INSTALL.md).
- On POSIX, SIGINT and SIGTERM end the staged health check. After a completed install, late signals preserve success and a closed stdout pipe reports an output error.
- On Windows, the staged health check exits with the installer.
- When another GridGrind installer is busy, wait for it to finish before retrying.
- Windows retries pruning versions in use. Uninstall distinguishes removal, an empty location, a refusal and resumed cleanup.
- Uninstall removes empty data directories created by the installer. Shared bin directories are preserved.
- Windows PATH edits preserve the existing registry type, unrelated entries and terminators. If an edit would lose information, installation can complete with manual PATH instructions.
- macOS installers use a target-specific ad-hoc signature identifier. Download the executable over command-line HTTPS.
- Windows qualification uses the signed Liberica GA JRE, retains its corresponding source and SBOM, and requires the system VC++ v14 runtime for installation and launch.
- Windows qualification accepts verified ZIPs with Mark-of-the-Web and preserves the mark on executable payloads. The launcher keeps its private JVM tied to its lifetime.
- The Windows launcher refuses JAR paths and arguments that would change in ANSI code-page conversion.
- Windows ZIPs use Deflate compression. Release preparation retains the versioned Windows desktop kits separately until clean desktop evidence permits Windows publication.
- Native Windows CLI workbooks can be read and saved atomically on qualified local NTFS.
- On qualified local NTFS, the Windows CLI can publish response files and recipe workspaces without overwriting existing files, and use bounded file secrets.
- Release preparation seals the approved native packages and common artifacts together. Independent QA verifies the sealed delivery before publication can proceed.
- Container builds use signed Ubuntu Snapshot indexes, can retrieve matching packages from the regular archive, and retry downloads before installation.
- Release tooling runs as a Python package. CI checks Python, shell, PowerShell, Go and workflow source. Active fuzz runs report the selected harness.
- After a first install is refused because the command path is occupied, retry with the same data directory and a different command directory.
- POSIX installers explain how to put GridGrind first on `PATH` when it is missing or shadowed, including on reinstall and retry. See the [install guide](docs/PORTABLE_INSTALL.md).
- Standalone CLI startup works offline without a hostname lookup or the resulting logging error on stderr.
- The CLI accepts `--help`, `-h` and `--version` as first arguments. The installer accepts those flags as sole arguments.
- The [quick start](docs/QUICK_START.md) uses the installed `gridgrind` command and shows contributors how to run it from a checkout.

## [0.79.0] - 2026-12-03

- Apple Silicon macOS users can install GridGrind with bundled Java 27 and remove it offline. See the [portable installer guide](https://github.com/resoltico/GridGrind/blob/v0.79.0/docs/PORTABLE_MACOS.md).

- Java execution and doctor implementations receive typed admission for bound calls. Update implementations of those ports to use the admitted plan and retained locations.
- Local application image builds require a staged context with the verified JAR. Follow the [container build instructions](docs/QUICK_START.md#container).
- Static doctor and static refusals skip native initialization. Plan stdin conflicts refuse before authority intake, and grant-only conflicts refuse after parsing.
- CLI authority requires a regular file. Authority JSON is limited to 16 MiB independently of request and payload sizes, with the first excess byte reported as INVALID_AUTHORITY.
- Release preparation verifies Java 27 project and repair headers and assembles both application images from the same JAR carried by the launcher archives.
- Reference and example generation runs independently of the CLI test runtime and preserves handwritten neighbors.
- Maintainers can generate a verified patch for the matching Temurin image, CI binaries and release source pins.
- Golden and container recipe checks batch workbook and sheet summaries in one persisted readback.
- Product and build-logic bytecode now targets Java 27, matching the existing Java 27 runtime requirement.
- Publication confirms remote state without repeating ambiguous writes, refreshes expired registry read credentials and retains redacted API and command diagnostics.
- Engine mutation reports use the repaired native classes required by the engine tests.
- Builds use Gradle 9.9.3, Kotlin 2.5.0, Error Prone 2.53.0, PMD 7.30.0 and Spotless 8.12.0.
- Managed images and CI use Temurin 27.0.1.1+4 and images use the authenticated 3 December Ubuntu snapshot.
- Contributor and release tooling uses Docker 29.10.1, Buildx 0.39.1, BuildKit 0.35.1 and the updated SBOM scanner.
- The bounded active fuzz task captures instrumentation warnings when Gradle uses its default console output.
- Java 27 performance trials preserve prepared inputs, freeze standalone JARs and clean up their processes and private workspaces on SIGINT or SIGTERM.
- Build checks declare directory-stream ownership and use the configured JDK for PMD type resolution. Tests use current Gradle and Jackson APIs.

## [0.78.0] - 2026-11-17

- GridGrind-owned code is AGPL-3.0-only. Contributions grant commercial relicensing rights; separate commercial terms require a signed agreement.
- DATE and DATE_TIME writes require the active workbook epoch and millisecond precision; out-of-range dates and finer fractions reject before mutation.
- Cell temporal reports distinguish interpreted, unrepresentable and non-temporal values while retaining raw numeric facts, including Excel's fictitious 1900 leap day.
- Chart reports expose stored sparse caches and declared titles without live-cell substitution. Drawing reports retain native units and bounds; update report consumers.
- COPY_SHEET preserves independent signature-line VML, previews and settings alongside comments; signature booleans follow their native true/false schema values.
- Native execution uses a private provider realm with fixed en-US rendering and a UTC civil-date bridge; host locale, time zone and parent provider classes remain unchanged.
- Verified native filename aliases share authority and snapshots; distinct hard-link names require separate grants and snapshot bytes. Ambiguous aliases refuse.
- Authored pictures and previews require bounded structural validation for their declared format before mutation; preserved native media remains opaque.
- Invalid authority documents reject with INVALID_AUTHORITY, their grant-file context and reliable JSON coordinates; unknown reader defects remain internal errors.
- Known malformed or prohibited workbook XML reports safe INVALID_WORKBOOK_CONTENT diagnostics; parser initialization and unexpected native failures remain internal errors.
- Standalone native logging emits bounded metadata frames on stderr; programmatic callers retain host logging. See [CLI settings](docs/CLI.md).
- ExecutionGrant requires maxInputSnapshotBytes; all external snapshots share that finite allowance. Authority JSON rejects duplicate, null, malformed, unknown and trailing content.
- Generic JSON mappers reject whole request/grant documents; use GridGrindJson.readRequest and readGrant so transport, structural and authority checks apply.
- Static refusals stop acquisition in execution and doctor; prepared capabilities require static, authority and source checks before operations can run.
- Concrete cell/range identity ignores anchors and case; reversed rectangles and equivalent selector aliases reject. Update consumers that relied on raw concrete spelling.
- Java writes require validated text, finite numbers and stored errors. Observations remain permissive; catalog lookup returns a closed typed result.
- Create-only publication uses qualified atomic no-clobber primitives. Results distinguish commit occurrence, verified content, collisions and durability; uncertain outcomes forbid blind retry.
- Run sessions own snapshots, native scratch and cleanup. Progress failures disable the sink once; cleanup retains primary failures and completed evidence.
- Snapshot overflow or failed reads block further reads in that run; cached snapshots remain reusable. CLI secret files enforce 65,536 actual bytes through EOF and reject malformed UTF-8.
- Prepared steps retain original authored source provenance separately from bound operands; assertion failures report original selectors alongside resolved observations.
- Request intake constructs canonical fragments once. JSON and CLI enforce the 16 MiB request limit while reading and retain independent source-occurrence diagnostics.
- Admission reports the actual backend and materialization requirements; prepared sources and terminal streaming observations share native views without dropping host acceptance.
- STREAMING_WRITE plans that mutate after an observation use the reported FULL_XSSF backend to preserve intermediate states; these plans require full workbook memory.
- Java authoring allocates IDs across all occupied step names; explicit collisions reject immediately without changing the builder or its next generated ID.
- Build, development and runtime share one pinned Temurin 27 JDK on Ubuntu 26.04. Source artifacts retain matching full JDK/build sources and authenticated OS package sources.
- Update Jackson to 3.3.0, Bouncy Castle to 1.87 and the vendor-verified dependency graph; refresh locked restores and bundled legal inventory.
- Compiler analysis uses NullAway 0.14.4; managed images select the authenticated 17 November Ubuntu snapshot for packages and corresponding source.
- Shaded JARs expose resolved runtime component identities to SBOM scanners, including Bouncy Castle, while retaining genuine publisher metadata.
- Builds use Gradle 9.9.1, managed Kotlin DSL and Spotless's built-in google-java-format 2.0; compiler checks reuse unchanged outputs.
- Releases validate immutable candidates before publication, then publish the reviewed JAR, sources and both image architectures without rebuilding.

## [0.77.0] - 2026-10-28

- JSON protocolVersion is now integer 1, replacing V3; regenerate requests from current templates and update consumers. Wire variants use type or status.
- CellValueSpec variants use value for scalar or source payloads and runs for rich text; update request producers. Explicit null is rejected instead of applying omission defaults.
- CLI automation must use explicit run, doctor, catalog, schema, recipe and template subcommands; flat command flags and implicit stdin selection are removed. See [CLI](docs/CLI.md).
- Java integrations use core specs, patches, reports, typed scalar records and the canonical grant; update model imports and constructors. Engine model mirrors are removed.
- Build and supported product runtime now require Java 27; the source/bytecode target is 26 to match stable compiler-analysis tooling.
- GridGrind-owned code uses MPL-2.0, retaining third-party terms. Previously distributed MIT copies retain their permissions; review source-distribution duties in [LICENSE](LICENSE).
- Apache POI 6.0.0 corrects Excel unary-minus precedence and picture-anchor movement during row/column edits; recalculated values and affected drawing layouts can change.
- POI 6 multiplication/division follows IEEE 754 directly; raw cached results can change at floating-point precision, so exact numeric expectations may need updating.
- Runtime libraries use current stable JSON, cryptography and XML releases, including Jackson 3.2.4 and Bouncy Castle 1.86; resolved dependencies and bundled legal notices are refreshed.
- CI uses updated pinned actions and Ubuntu 26.04 runners; build and contributor toolchains use Azul 27.
- Java formatting calls the current google-java-format 1.37 API directly through Spotless, avoiding its obsolete upstream adapter; formatter-only javac exports are declared in gradle.properties.
- CLI detects failed console streams, including broken pipes, and returns nonzero; transport failure does not undo an already published workbook.
- Bundled Woodstox components retain their BSD, MIT and Apache 1.1 terms in delivery notices; unused shaded interactive tooling and build metadata are excluded.
- Request, grant and response JSON Schemas are available through schema subcommands; structured intake diagnostics preserve independent valid fragments and exact JSON locations.
- Pure authoring, recipes and discovery live in core; JSON codecs and schema handling live in json, allowing model-only Java consumers to omit the workbook engine.
- Build logic uses Kotlin and the declared Java target. Runtime and POI parity tests live in engine; architecture-tests verifies product boundaries and record wire leaves.
- Unchanged compiler outputs are reused; bundled JARs stay up to date locally but are no longer copied into the build cache.
- Coverage and mutation scores are advisory; custom source-shape budgets are removed. Run ./gradlew mutationReport for the configured mutation scopes.
- Fuzzing uses JQF 3.0 on Java 27. Root check replays committed seeds; ./gradlew fuzz selects bounded active runs. Jazzer, its agent bootstrap and the nested fuzz build are removed.
- Active JQF uses a checksum-pinned prepared agent for sealed classes; rejected instrumentation and unexpected agent classpath sources fail the run.
- JQF active runs retain explicit invariants and coverage feedback; generic security-sink sanitizers and comparison/value profiling are not provided by the new driver.
- check.sh uses one Gradle task graph for deterministic checks, coverage and distributions. Docker and contributor-container suites are separate Gradle tasks.
- Local builds use 0.0.0-dev. Version tags drive verified releases and multi-architecture containers; release notes require one nonempty, dated changelog entry matching the tag.
- Active fuzzing defaults to 60 s, 10,000 executions and 32 KiB inputs, with one retained corpus. Unreviewed findings block another run; see [fuzzing](docs/FUZZING.md).
- Mutation reports reuse unchanged inputs and cover native validation paths. PIT uses 512 MiB heaps and at most four workers; focused class/test/mutator selections support short probes.
- Docker CI runs alongside deterministic checks while Gate requires both. Configuration-cache diagnostics retain three reports after check; shared cache writes stay on the default branch.
- Failed Docker and contributor-container checks retain diagnostic reports for seven days; release staging retains verified delivery inputs for one day before publication.
- Runtime images use Corretto 27 on Debian 13; matching container sources, package manifests and checksums accompany releases.
- Container retention follows verified manifest graphs, preserving retained image parts and leaving unassociated versions untouched.

## [0.76.0] - 2026-09-09

### Added

- Added mandatory host-owned execution grants for Java, CLI execution, and bound request doctoring. Grants narrowly authorize exact readable resources, operation IDs, workbook scope, publication intent and destination, approved secret references, and host-required acceptance conditions. The CLI provides `--print-grant-template` for the canonical fail-closed grant document.
- Added V3 typed secret references and explicit Java/CLI secret resolvers. Secret material is resolved only for approved references, cleared from mutable buffers where possible, and excluded from plans, diagnostics, journals, progress events, generated artifacts, and result evidence.
- Added host-required terminal assertions, strict post-mutation formula evaluation, and before-and-after semantic preservation checks. These requirements run independently of authored plan assertions and block publication when they are not established.
- Added host-required byte preservation for explicitly named OOXML package parts. GridGrind compares the immutable materialized source part with the structurally reopened staged artifact before publication and blocks publication when the bytes differ.
- Added typed execution evidence for admitted canonical operation effects and materialized-input identities, structural, computational, task-specific, preservation, and presentational claims. Evidence deliberately records only facts GridGrind established and never infers presentation quality from OOXML structure.
- Added product-wide architecture, regression, mutation, and fuzzing coverage for the V3 grant, secret, operation-semantics, host-acceptance, staged-publication, and evidence boundaries, including the packaged CLI and container surfaces.

### Changed

- Replaced the current request and result wire contract with V3 only. V2 request handling, inline secret fields, and legacy publication-result shapes are rejected rather than translated.
- Replaced parallel operation classification with one canonical operation-semantics model shared by generated catalog discovery, Java authoring, request analysis, doctoring, full-XSSF execution, streaming-write execution, and event-read execution. The model owns each operation's effect footprint and execution constraints.
- Reworked Java and CLI execution around one non-bypass admission path: every executable request receives a grant, all permitted source-backed resources are materialized before workbook work, and the same authority, secret-resolution, target-scope, operation, and acceptance rules apply across every execution mode.
- Replaced final-destination truncate-and-copy persistence with verified private staging and qualified atomic publication. `WorkbookResult.persistence.publication` now reports `NOT_ATTEMPTED`, `NOT_PUBLISHED`, `PUBLISHED`, or `UNCERTAIN`; a published result records the final path, SHA-256, byte size, staged-artifact verification, and established durability level.
- Updated the Kotlin Gradle plugin to `2.4.20`, PMD to `7.27.0`, Spotless to `8.10.2`, `actions/setup-java` to `6.0.0`, `docker/setup-qemu-action` to `4.3.0`, and the pinned Azul Zulu 26 builder and runtime image digests.

### Fixed

- Corrected publication failure reporting so GridGrind never reports a destination as unpublished after it may have changed. Failures now distinguish `NOT_ATTEMPTED`, proven `NOT_PUBLISHED`, `PUBLISHED`, and `UNCERTAIN`; uncertain publication explicitly prohibits blind retry.

## [0.75.0] - 2026-08-31

### Added
- Added `--materialize-recipe --lookup <id> --workspace <new-directory>` to publish an asset-backed recipe into one new workspace atomically, including its request file and every declared asset.
- Added a dedicated `check_mutation.sh` entrypoint and scheduled PIT `1.30.0` workflow for the reviewed contract, engine, CLI, and architecture-rule scopes; it validates configured class and test patterns against compiled bytecode, requires all four reports, and accepts only killed mutations.
- Added ArchUnit `1.5.0` architecture verification to the normal repository gate, with an independent ArchUnit/Jupiter task pair that imports only the five product modules and enforces the fail-closed rule inventory for dependency direction, public-surface isolation, closed model variants, formula ownership, and POI access.
- Added fail-closed runtime legal-inventory verification to both CLI checking and fat-JAR packaging so any resolved dependency or version drift requires an explicit artifact-license and NOTICE review before it can ship.

### Changed
- Updated NullAway to `0.14.1`.
- `--print-recipe` now emits only self-contained recipes; asset-backed recipes direct callers to `--materialize-recipe`, which requires a new workspace and does not accept `--response`.
- Formula autosizing now uses existing cached results or formula text without evaluating formulas or changing cached workbook values.
- Invalid JSON diagnostics now include one-based line and column coordinates alongside UTF-8 byte offsets, and unknown type diagnostics list the valid values for their request union.
- Generated named-range templates now use the matching `RevenueRange` placeholder.
- Refactored the internal protocol-catalog lookup model into a closed record family with centralized lookup presentation and search behavior, preserving the published lookup payload while making the model boundary explicit.
- Expanded Jazzer generation and deterministic replay with explicit-list boundary cases, delimiter-rejection cases, oversized row-work cases, and CR-only syntax inputs.

### Fixed
- Corrected the distributed legal inventory and packaging: the Eclipse Distribution License v1.0 terms for Jakarta Activation and Jakarta XML Binding are now reproduced with their component-specific notices and identified by their `BSD-3-Clause` SPDX identifier; required upstream NOTICE attributions and Jackson Core's shaded FastDoubleParser, Schubfach, MIT, Boost 1.0, and BSD 2-Clause terms are retained; the source-only Gradle wrapper and the Apache POI Custom XML workbook embedded as a packaged recipe asset are attributed with exact provenance and distribution scope; Gradle-generated launcher archives expose legal files directly; the standalone release JAR embeds them and identifies its aggregate license posture as multiple rather than MIT-only; patent prose no longer implies an unperformed clearance or separate non-assertion pledge; and the container no longer publishes an incomplete aggregate OCI license expression.
- Corrected the contributor foundations table so its Jackson Databind, JUnit Jupiter, Log4j Core, and Kotlin versions match the canonical Gradle version catalog.
- Corrected contributor references that still described the published runtime image as Alpine-based and named superseded Gradle and JUnit versions.
- Configured PIT worker JVMs with the same Java 26 native-access allowance as the packaged CLI, removing restricted-foreign-function warnings during mutation verification.
- Made packaged JAR rebuilding fail closed so a stale artifact cannot mask a failed Gradle build during verification or publication.
- Rejected XML 1.0-invalid authored cell and rich-text characters before workbook mutation instead of silently replacing them during OOXML persistence.
- Rejected reversed ranges, range/grid dimension mismatches, and oversized cell- or row-materializing plans before Apache POI authoring.
- Rejected conditional-formatting rules that neither apply a style nor act as a `stopIfTrue` barrier, and made CLI request rejections use the documented exit status consistently.
- Corrected the Docker build context so packaged asset-backed recipes, including custom-XML workflows, retain their required workspace assets in the published image.
- Corrected explicit data-validation lists so delimiter-bearing values are rejected rather than split, and the 255-character limit applies to the complete stored formula.
- Corrected CR-only JSON diagnostics to report the right line and column.
- Corrected the generated `SET_RANGE` catalog template so its target and typed grid dimensions agree.

## [0.74.0] - 2026-08-28

### Added
- Added machine-readable protocol-catalog scalar constraints and operation preconditions, including exact formats, lengths, numeric bounds, integral values, required nonblank text, and `.xlsx` path suffixes where the public contract enforces them.
- Added caller-actionable diagnostics for circular formula evaluation, source and output paths that name directories, create-new output collisions, and a leading UTF-8 byte-order mark; diagnostics retain the relevant authored location when one exists.
- Added typed response-transport reasons for an existing, directory, unwritable, or late-failing `--response` destination so automation can distinguish an undelivered result from a result written to stdout.

### Changed
- Updated the Gradle Wrapper to `9.7.1`; the aligned JUnit BOM, Jupiter, and Platform Launcher to `6.1.3`; Jackson Databind to `3.2.2`; the Error Prone Gradle plugin to `5.1.1`; and NullAway to `0.14.0`.
- Replaced nullable `CellStyleReport.border` side facts with explicit `NONE`, `DEFAULT_COLOR`, and `COLORED` variants, allowing exact style readback to feed `EXPECT_CELL_STYLE` without null padding.
- Replaced flat assertion outcomes with tagged `PASSED` and `FAILED` variants; each failed entry in `assertions[]` now carries its complete target, authored assertion, and observed evidence.
- Replaced conditional-formatting threshold payloads with explicit `MIN`, `MAX`, `NUMBER`, `PERCENT`, `PERCENTILE`, and `FORMULA` variants, separating authorable threshold inputs from factual readback-only states.
- Replaced generic workbook-qualified cell addresses in formula evaluation targets with the dedicated `FormulaCellTarget` model and removed the unreachable `CELL_BY_QUALIFIED_ADDRESSES` selector from the request contract.
- Aligned named-range operation targets, generated step templates, doctoring, execution, and protocol-catalog metadata on the same scope-specific selector contract; table-row selectors remain supported nested inputs.
- Changed normal `FORMULA` authoring to validate after preceding mutations are present and to retain the authoring step when a later operation surfaces a formula failure; `RAW_FORMULA` remains intentionally opaque.
- Changed `--response` execution to reserve a new no-follow destination after request validation and before input binding or workbook work, preserving the requested create-new transport contract without replacing an existing response file.
- Improved protocol-catalog discovery so exact identifiers rank first, partial multi-term searches remain useful, and `FILE` hyperlink documentation explicitly states that relative targets are resolved from the saved workbook's directory.

### Fixed
- Corrected all data-validation comparison operators so their persisted OOXML and reopened workbook semantics match the authored Excel rule.
- Corrected defined-name and table-name validation to accept supported Unicode identifiers, while preserving factual readback of names already stored in existing workbooks.
- Corrected named-formula health analysis to inspect workbook-aware formula references, handling quoted sheet names, escaped apostrophes, multiple references, and unparseable formulas without guessing sheet names.
- Corrected calculation handling for circular formulas: strict evaluation reports `CIRCULAR_FORMULA_REFERENCE`, while lenient calculation reports the unevaluable formula without treating ordinary evaluated Excel errors as unevaluable.
- Corrected factual formula inspections so `GET_FORMULA_SURFACE` and `GET_CELLS` with only the `FORMULA` facet can read `RAW_FORMULA` cells without requesting evaluation.
- Corrected doctoring and execution preflight to preserve caller-correctable request-size and request-path codes, detect ordered formula-and-column-edit conflicts, and reject invalid output leaves before workbook mutation.
- Corrected response-file handling so an existing requested response path stops execution before workbook side effects and cannot leave a stale payload reported as a successful execution result.
- Corrected request diagnostics to retain exact nested collection and tagged-union JSON paths and byte offsets instead of collapsing failures onto a broader parent or an unavailable location.
- Corrected source and output path classification, create-new collision handling, and encrypted-workbook diagnostics so public responses use authored paths rather than private materialization paths.
- Corrected `SAVE_AS` to create missing contained destination parents while retaining fail-closed no-follow path checks.
- Corrected leading UTF-8 byte-order mark handling: exactly one mark at byte zero is ignored with `UTF8_BOM_IGNORED`, and later marks remain invalid JSON.
- Corrected the shared drawing and signature PNG asset so generated workbooks open in LibreOffice without a media CRC warning.

## [0.73.0] - 2026-08-21

### Added
- Added the public conformance record for deterministic responses, fail-closed request-path capability, and the explicitly environment-sensitive signature-preview boundary.
- Added compact JSONL live progress on stderr for `execution.journal.level=VERBOSE`. Each event carries a timestamp, lifecycle category, status, and optional authored step identity; `FAILED` events additionally carry their problem code. Events never carry free-form detail or declared-secret values, and `--pretty` affects only the primary payload.
- Added `execution.assertionMode=COLLECT` for terminal verification phases: every assertion is evaluated and reported before the first canonical assertion failure is returned; static validation rejects any mutation after the first collected assertion.
- Added `WORKBOOK_NOT_OPENABLE` for corrupted, truncated, non-zip, or non-workbook OOXML source packages and `ENCRYPTION_SOURCE_NOT_PRESERVABLE` for encrypted source envelopes outside the AGILE write contract, separating explicit request-policy failures from cryptographic failures.
- Added `RAW_FORMULA` for opaque OOXML formula-body authoring when newer Excel syntax cannot be parsed by POI. Formula character data is XML-safe across full and streaming writes, while forbidden XML controls and invalid framing are rejected as `INVALID_FORMULA_TEXT`.
- Structured request warnings now carry a typed `location`, distinguishing step-owned warnings from request-path warnings; contained absolute request paths emit `NON_PORTABLE_ABSOLUTE_PATH` with their exact path role.
- Request doctoring now reports every independently observable request-intake defect in one response, including duplicate keys, unknown fields, omitted required fields, explicit nulls, malformed scalar values, missing or unknown type discriminators, and constructor-level field validation failures; valid sibling fragments remain available for safe preflight rather than being discarded after the first defect.
- Protocol catalog field descriptors now publish `secret: true` for authored credential-bearing fields, allowing consumers to identify values that diagnostics and telemetry must never reproduce.
- Added the plural `CommandError` result for command failures before workbook execution, with `status=REJECTED` and a nonempty canonical `problems[]` collection. Request locations retain exact UTF-8 offsets and duplicate-property identity where the source contains an offending token.
- Added stable `GridGrindWarningCode` values to every structured request warning so warning consumers no longer need to infer meaning from prose alone.

### Changed
- Existing-workbook persistence now requires an explicit total OOXML security policy: encryption is `NONE`, `ENCRYPT`, or `PRESERVE_SOURCE`; signature is `NONE` or `SIGN`; a writing existing source must declare both axes.
- The Docker image now uses the glibc-based Zulu 26 runtime so mounted workspaces retain the required secure no-follow directory handles for request-owned output paths; the container workflow remains fail-closed when that capability is unavailable.
- Formula text now uses one exact OOXML `<f>`-body convention: `FORMULA` and `RAW_FORMULA` values must not begin with `=`. Lenient `EVALUATE_ALL` and `EVALUATE_TARGETS` keep unevaluable formulas unchanged, report `PARTIAL`, and emit `FORMULA_NOT_EVALUATED`; `REQUIRE_EVALUATION` is the explicit strict strategy, while `DEFERRED_CALCULATION` reports capabilities without attempting server-side evaluation.
- Static request validity now has one contract layer shared by request analysis, doctoring, normal execution, and protocol-catalog target discovery. A known selector shape now binds independently of the operation that received it, and an incompatible pair is reported at `steps[i].target.type` as `INVALID_REQUEST` instead of being mislabeled as a malformed request shape. Execution-mode compatibility, calculation ordering, and persistence compatibility use that same static contract rather than separate runtime rules.
- The request and response contract now uses protocol version `V2` exclusively; `V1` requests are rejected. Request-side tagged unions use the uniform `type` discriminator, including colors, fills, drawing shapes, and named-range targets, while unrelated report-domain `kind` fields retain their established meanings.
- Protocol-catalog field requirements now derive from each request record's effective JSON creator contract and selected-union discriminator, including explicit defaultable fields and JSON property names, instead of catalog-local required or optional field lists.
- Optional boolean request fields now declare their effective wire default in the request model and protocol catalog as `defaultBoolean`, so omission resolves consistently while explicit `null` remains invalid.
- Sensitive request diagnostics now use the contract's exact secret-owner JSON paths rather than global text replacement, so a problem at a credential path is safely generic without corrupting unrelated workbook data or diagnostic text that happens to contain a short secret; workbook, revisions, and OOXML encryption passwords are declared as secret fields, and last-resort failures use the canonical internal-error title instead of arbitrary throwable text.
- Refreshed build and release dependencies to NullAway `0.13.8`, the Kotlin Gradle plugin `2.4.10`, JUnit `6.1.2`, Jackson Databind `3.2.1`, Bouncy Castle provider `1.85.2` (with current PKIX/util artifacts at `1.85`), Log4j `2.26.1`, JSpecify `1.0.1`, Google Java Format `1.36.1`, PMD `7.26.0`, Gradle Shadow `9.6.1`, Spotless `8.10.0`, `actions/checkout` `7.0.1`, `actions/setup-java` `5.7.0`, Gradle Actions `6.3.0`, `docker/login-action` `4.6.0`, `docker/setup-buildx-action` `4.3.0`, and `docker/metadata-action` `6.2.0`.
- Style authoring now names partial updates honestly: the catalog and request model use `CellStylePatchInput` for `APPLY_STYLE.style`, while the separate complete `CellStyleReport` remains the factual readback shape. Cell-style and conditional-formatting patches now share `BorderSideInput` and `ColorInput`, so RGB, theme, indexed, and tint color references have one consistent authoring vocabulary.
- Command failures now use `CommandError` directly instead of a parallel CLI diagnostic wrapper. `REJECTED` describes only that workbook execution never began; the canonical problem's category continues to describe the fault domain.
- Execution results now use `WorkbookResult` exclusively. The top-level result owns optional `planId`, common journal, persistence, warning, assertion, and inspection fields on both outcomes, and only `FAILED` carries the singular canonical `problem`.
- Normal CLI output now has one primary channel: stdout without `--response`, or the requested response file with it. The CLI no longer mirrors an equivalent failure payload on stderr.
- `VERBOSE` now streams its fine-grained lifecycle progress as compact JSONL to stderr instead of duplicating events in `WorkbookResult.journal`; response-file fallback remains one structured transport notice on that same channel.
- Recipe-catalog entries now publish the structured `advisory` field with `requiredWorkspacePaths[]` instead of `workspaceMode`, making self-contained and asset-required preparation directly discoverable without prose parsing.

### Fixed
- Docker builds now pin the Zulu builder and runtime as verified multi-architecture manifest lists, and the smoke gate rejects a base image without both `linux/amd64` and `linux/arm64/v8` variants before building. This prevents architecture-specific `/bin/sh` execution failures on supported hosts.
- Existing-workbook writes no longer inherit encryption or signatures by omission. `PRESERVE_SOURCE` now rejects plaintext or write-incompatible encrypted sources during non-mutating preflight, signing material is fully validated before workbook mutation, `signature: NONE` physically removes source signatures, and `SIGN` replaces them with a fresh signature.
- Request intake now rejects non-finite or precision-losing IEEE numeric literals as `NUMBER_NOT_REPRESENTABLE` at their exact JSON path and UTF-8 token offset, while accepting ordinary decimal forms such as `0.1`, `1e0`, and `100.00`.
- Request-owned workbook, persistence, formula-environment, signing-material, and file-backed input paths now share one fail-closed boundary: absolute and relative escapes are rejected, all reads are materialized through no-follow descriptor bindings before mutation, and output commits recheck the bound directory topology before writing. Symlinks are never followed, and the documented residual concurrent-topology window is explicit rather than silently overstated.
- Request doctoring now batches independent source-backed-input and existing-workbook preflight failures whenever a complete request is available, including alongside static contract findings; execution performs the same preflight only after static validation passes, and any preflight failure completes zero steps and persists no workbook. Source-backed input failures retain their exact authored `context.json.jsonPath`, and execution selects the same ordered primary preflight problem that doctoring reports.
- Request diagnostics now distinguish `READ_REQUEST` structural intake from `BIND_REQUEST` creator-contract failures, preserving phase-first deterministic ordering even when a constructor failure appears earlier in the JSON payload.
- Asset-backed recipe printing now keeps stderr free of ad hoc portability prose; callers discover the required workspace assets through the catalog's structured `advisory` and `requiredWorkspacePaths` fields, and response-file fallback emits only its one structured transport notice.
- Execution now rejects static semantic request violations before constructing execution bindings, returning the same ordered `CommandError.problems[]` core as request doctoring instead of a pre-mutation `WorkbookResult` failure, including distinct authored violations that happen to share the same message.
- Last-resort CLI failures now use the explicit `CLI_RUNTIME` problem stage before workbook execution, and an unwritable primary stdout stream terminates with a nonzero exit rather than appending a second diagnostic payload.
- `CommandError` deserialization now requires its fixed `status="REJECTED"` value instead of silently accepting contradictory or absent status input.
- Unexpected failures raised after workbook execution begins now retain the `WorkbookResult` envelope with `status=FAILED`, including the requested `SAVE_AS` or `OVERWRITE` intent as `NotWritten`, instead of being mislabeled as pre-execution `CommandError` rejections.
- An unavailable stdout transport no longer moves a primary diagnostic to stderr; GridGrind exits nonzero rather than emitting a competing result schema on the transport channel.
- `INTERNAL_ERROR` problems now use the canonical public title in their messages and causes instead of exposing arbitrary runtime exception text.
- Constructor-level and cross-fragment request diagnostics now resolve `PATH_BYTE_OFFSET` to the exact authored member or array token named by their JSON path; when no authored token exists, diagnostics retain the path without fabricating a byte coordinate.
- Request structural analysis now validates every authored occurrence of a known field, so a duplicate-key finding no longer hides an independently provable malformed, explicit-null, unknown-type, or nested-step problem in the repeated value.
- Duplicate root fields no longer leave an arbitrary first value available as a bound request fragment: the affected field, including `steps`, remains explicitly unbound while unrelated valid siblings remain available for analysis.
- Request-read diagnostics now anchor every object-member finding, including malformed scalar, explicit-null, unsupported-enum, and unknown-discriminator cases, at the property's opening quote; array-element and root-value findings retain their value-token offsets.
- Request intake now rejects trailing object and array commas, reports root-level non-JSON whitespace at byte zero, and classifies explicit `null` protocol versions and union discriminators with the same omission-only message used by every other request field.
- Request intake now distinguishes malformed UTF-8 from syntactically invalid JSON: non-UTF-8 request bytes fail as `INVALID_ENCODING`, while valid UTF-8 JSON syntax failures retain their existing `INVALID_JSON` classification and source coordinates.
- Request analysis now owns typed conversion from one tolerant parse: a syntax-faulted subtree cannot bind as valid, constructor-invalid fragments are retained as explicit intake findings, unaffected siblings remain available for analysis, and execution and doctoring share the same ordered problem collection instead of re-decoding the raw request. When a union discriminator is malformed, unknown fields that no variant permits are still reported; every valid authored discriminator branch contributes its independently provable shape findings without re-scanning raw members for each branch.
- Normal execution no longer drops independent structural request findings after the first one: it now returns the same deterministic problem collection as request doctoring before any workbook work starts, preserving exact value offsets and duplicate-key metadata rather than reconstructing a singular legacy location.
- Doctoring no longer rewrites malformed authored steps into synthetic placeholders to continue analysis, so every reported structural defect remains tied to the original request and no fabricated plan data can affect later diagnostics.
- Shadow packaging now feeds every `META-INF/services/**` descriptor to the service-file merger and rejects duplicate final JAR entries, preventing ServiceLoader registrations from being silently lost during distribution assembly.
- Conditional-formatting style write and readback no longer collapse theme, indexed, or tint color references to an RGB-only side channel; the documented examples and promoted request-fuzz fixtures now use the same tagged `ColorInput` shape enforced by the protocol.
- Response-file delivery now stages each payload beside its final destination, so a failed write leaves no partial response file and never replaces an existing one. When delivery falls back to stdout, GridGrind preserves the already-rendered, secret-safe primary payload unchanged and emits only one transport-only stderr notice rather than fabricating a secondary transport problem or changing the result status.
- Problems and warnings now use a total deterministic order across pipeline phase, source position, step, duplicate occurrence, code, and a nonserialized internal phase-local tie-breaker.

## [0.72.0] - 2026-07-06

### Added
- `--print-recipe-catalog --lookup <id>` now publishes one view-specific recipe detail payload for both built-in examples and task starters, including top-level `intentTags`, the exact runnable `requestProfile`, and task-specific descriptors such as `discoveryProfile`, while the bare catalog remains a compact browse index.
- Scoped protocol-catalog lookups can now publish shared top-level `notes` referenced by stable entry-local `noteRefs`, so reusable rules such as request-owned path handling appear once in machine-readable form instead of being inlined into every matching entry.

### Changed
- CLI execution scratch now uses one private per-run directory instead of request-root `.gridgrind/tmp`: without `--temp-root`, GridGrind creates that scratch directory under the OS temporary-file root; with `--temp-root <path>`, it creates the private per-run scratch directory under the supplied parent path and removes it after the command finishes.
- OOXML write encryption now owns one explicit strong-only request contract: `persistence.security.encryption` is mode-less and AGILE-only, `cipher`/`hash` default to `AES_256` / `SHA_512`, the write allowlist is limited to `AES_256` or `AES_192` plus `SHA_512`, `SHA_384`, or `SHA_256`, and package-security readback continues to report broader factual legacy modes such as `STANDARD` without making them authorable.
- `SET_CONDITIONAL_FORMATTING` now owns its target ranges exactly once: the request target must be `RANGE_BY_RANGE` or `RANGE_BY_RANGES`, the action body carries only the ordered rule definition, and the legacy body-owned `conditionalFormatting.ranges` shape is rejected instead of duplicating the selector contract.
- CLI diagnostics now use one canonical `CliDiagnostic` envelope around the full `problem` core across stderr and stdout-fallback cases, so argument errors, help and discovery failures, request read and validation failures, execution-side stderr diagnostics, and response-write collisions all preserve one problem model plus transport metadata instead of projecting parallel failure schemas.
- Built-in examples and official task starters now derive from one canonical recipe registry, and `--print-recipe-catalog`, `--print-recipe`, and `--print-recipe-keyword-match` now expose example and task views over that same source instead of parallel generators.
- Recipe keyword discovery now ranks against the unified published recipe registry and keeps its browse surfaces compact: list rows stay uniform across example and task views, while detail payloads keep shared concepts such as `intentTags` and `requestProfile` at consistent top-level locations.
- Help, operator, and Docker guidance now treat the bare `--print-protocol-catalog` output as the compact index, route reusable contract rules through scoped `--lookup` `notes`, standardize bind-mounted container commands on `/work`, and teach `--user "$(id -u):$(id -g)"` for ordinary host-owned workspaces.
- Refreshed the container publication workflow action pins to the current GitHub Actions majors used by the release pipeline.

### Fixed
- Encrypted OOXML open/save flows no longer materialize plaintext workbooks under the request tree, execution root, or `--temp-root` parent: decrypted and pre-encryption plaintext temp packages now stay in private OS temp and the CLI no longer leaves residual `.gridgrind/tmp` scratch directories behind after ordinary runs.
- The published Java authoring example and guide no longer teach request-root scratch usage: in-process examples now bind one caller-owned private temp root explicitly, recommend placing it outside the request workspace, and show that callers should clean it up after execution.
- `GET_PACKAGE_SECURITY` now validates each OOXML signature part before reading its signer certificate, so signed workbook readback once again includes factual `signer { subject, issuer, serialNumberHex }` identity on valid signatures instead of dropping signer metadata while still reporting `state=VALID`.
- OOXML-encrypted workbook persistence no longer relies on Apache POI's weak preset constructor: GridGrind now builds the AGILE write envelope explicitly, default encrypted fixtures and parity assets read back as `AES_256` / `SHA_512`, and implicit encrypted-source preservation now refuses to carry forward legacy or unsupported source envelopes without an explicit supported write choice.
- Cell error literals now split cleanly by direction: authored inputs accept only the seven valid stored OOXML error tokens, while readback and formula evaluation report a nine-token GridGrind-owned vocabulary that also covers `#CIRCULAR_REF!` and `#FUNCTION_NOT_IMPLEMENTED!`, preventing Apache POI sentinels from leaking either to the wire or into saved workbook XML.
- CLI recovery suggestions no longer fabricate the unrelated `--print-protocol-catalog --search "sheet layout"` command, response-path fallback diagnostics now stay transport-only instead of duplicating facts already owned by `problem` and `problem.context`, and recipe no-match results now return the published intent-tag vocabulary instead of an empty recovery surface.
- SUMMARY execution journals now retain their published compact per-step summaries instead of dropping `journal.steps` entirely, and repeated SUMMARY responses serialize byte-identically because step and phase timing telemetry stays stripped while resolved targets and outcomes remain intact.

## [0.71.0] - 2026-07-02

### Added
- Added machine-readable projection metadata to the protocol catalog: the compact index now publishes `fieldMetadataKeys`, `CellReadProjection.facets` publishes `enumValueDocs`, and facet-gated cell-report fields publish `projectedByFacets`, so agents can derive request-to-field mappings such as `VALUE -> textValue|numberValue`, `FORMAT -> displayValue`, `RICH_TEXT_RUNS -> runs`, and `TEMPORAL -> temporal` from the catalog itself.
- Added a richer public cell-readback contract across `GET_CELLS`, `GET_WINDOW`, `GET_SHEET_SCHEMA`, and assertion observations: the readback vocabulary now uses `TEXT`, numeric date-like cells can project `temporal { isDate, kind, isoValue }`, and rich-text runs are exposed as an opt-in projection facet instead of a standalone readback discriminator.

### Changed
- Documented the shipped JSON examples and generated package-security workbook as CLI-owned derived artifacts regenerated from the built-in example registry via `./scripts/sync-generated-examples.sh`, so repository fixtures, packaged discovery output, and verification all point at one source of truth.
- JSON-native CLI payloads are now compact by default across request templates, discovery output, doctor reports, execution responses, and structured identity surfaces; `--pretty` is the explicit opt-in for indented JSON, while `--format text|structured` now applies only to prose-oriented help, version, and license surfaces.
- Protocol discovery now revolves around the compact `--print-protocol-catalog` index plus summary-first `--search` and scoped `--lookup`; the older monolithic `--full` catalog dump is no longer part of the CLI grammar.
- Request envelopes now carry the sparse wire contract all the way through nested execution policy: `execution.mode`, `execution.journal`, and `execution.calculation` default independently when omitted, emitted request templates stay minimal, and the public docs/examples no longer reintroduce boilerplate execution-policy blocks.
- Execution responses now publish one canonical top-level persistence outcome on every success and failure, `SAVE_AS` requires explicit `ifExists=REJECT|REPLACE`, `REPLACE` enables create-or-replace writes, and shipped save-producing examples and task starters now use rerunnable `REPLACE` output.
- Cell-returning reads now default to smaller, more explicit payloads: `GET_WINDOW` is sparse unless `includeBlanks=true`, `GET_CELLS`, `GET_WINDOW`, and `GET_SHEET_SCHEMA` share `projection.facets`, facet-gated fields such as `style`, `displayValue`, `hyperlink`, `comment`, `formula`, `runs`, and `temporal` appear only when requested, and the public examples/templates now default row and range payloads to the canonical `TYPED`/`cells` wrappers.
- Container and operator guidance now standardizes on the image's prepared `/work` directory, so Docker examples, help surfaces, and verification all teach one mounted-working-directory contract instead of ad hoc `-w` overrides.
- Tightened the release control plane so archiving older root changelog history now pairs with deleting any no-longer-widening `release-ledger` exception, keeping the live release ledger within the default governance budget instead of carrying stale reviewed carve-outs forward.

### Fixed
- Rebuilt request intake, doctor batching, and CLI read-failure reporting around typed request-problem descriptors plus a structural Jackson intake detector that derives missing-member failures from the effective creator/discriminator contract instead of downstream prose re-parsing, covering missing required fields, missing type discriminators, explicit `null` placeholders, unknown fields, and nested step payload shape failures.
- Tightened request diagnostics so `context.jsonPath`, public messages, and resolutions stay pinned to the exact offending request value across nested step payloads, duplicate `stepId` detection, non-`.xlsx` workbook path validation, unknown-field failures, and execute-surface step-envelope and target-shape reconstruction without duplicated path segments.
- Aligned the request DTO, doctor, and fuzzing stack with the documented omission defaults for `execution`, `formulaEnvironment`, and OOXML persistence-security blocks, including per-axis execution normalization and serialization so sparse wire payloads now parse and re-emit exactly as documented instead of reviving implicit boilerplate defaults.
- Persist-workbook failures no longer serialize a second `problem.context.persistence` object alongside the canonical top-level response `persistence` outcome, and the failure context now points directly at `sourceWorkbookPath` or `persistencePath`.
- Locked the schema/readback vocabulary end to end: schema `observedTypes` and `dominantType` now reject stale non-canonical tokens such as `STRING`, Jazzer and round-trip carriers now speak the same `TEXT`-first public contract, and compact-payload regression tests now pin the default one-cell and sparse-window response sizes.
- Corrected the public protocol catalog for projection-aware cell reads so defaulted `projection` and `includeBlanks` fields are no longer over-declared as required, facet-gated readback fields no longer masquerade as always present, and lookup payloads now match the runtime omission and defaulting rules.
- Rewrote the `GET_WINDOW` and `GET_SHEET_SCHEMA` limit rationale to match the shipped sparse-window contract, and `GET_CELLS` now shares the same deterministic `250,000`-cell cap so all cell-returning read surfaces reject oversized requests before workbook IO instead of leaving exact-address reads effectively unbounded.

## [0.70.0] - 2026-06-30

### Added
- Added `UNSUPPORTED_FORMULA_CONSTRUCT` as a public problem code for authored formulas that parse successfully but rely on unsupported constructs such as `LAMBDA` and `LET`.

### Changed
- Request envelopes can now omit the default `execution` and `formulaEnvironment` blocks; emitted request templates, built-in examples, task starters, and protocol docs now use the minimal envelope while still defaulting omitted blocks to `FULL_XSSF` / `SUMMARY` / `DO_NOT_CALCULATE` and an empty evaluator environment.
- The packaged shadow distribution is now the only install/archive path: the legacy thin `installDist` / `distZip` / `distTar` tasks no longer materialize a second launcher tree, `installShadowDist` cleans leftover thin-script artifacts, and the README, quick-start guidance, and CLI distribution verification now all describe and test one canonical `gridgrind` launcher contract instead of split launcher paths.
- Refreshed the shared maintenance baseline to Gradle `9.6.1`, JUnit `6.1.1`, NullAway `0.13.7`, Spotless `8.7.0`, `actions/checkout` `7.0.0`, `actions/setup-java` `5.3.0`, and `gradle/actions` `6.2.0`, and taught Dependabot to stop opening duplicate root-wrapper PRs from the nested `/jazzer` build.
- The public error catalog now gives each problem code cause-specific resolution text instead of falling back to one generic recovery message.
- Refreshed the developer and operator docs to the live Gradle `9.6.1`, Jackson `3.2.0`, JUnit `6.1.1`, Log4j `2.26.0`, and doctor-request batching contract so first-contact guidance and contributor references match current HEAD.

### Fixed
- Request intake now rejects malformed mismatched JSON container closers without stalling, accepts only RFC JSON whitespace, and classifies unrepresentable numeric and temporal scalar values at their authored path and UTF-8 byte offset before typed binding; late payload failures also retain their owned request location in CLI diagnostics.
- Help, `--help-protocol`, and `--response` prose now match the real stdout/stderr contract: transport and argument failures emit structured JSON on stderr, executed request failures remain primary stdout payloads, and `--response` write-fallback notices now describe the structured failure report that is actually written.
- Explicit `null` placeholders now produce the dedicated message `Field '<x>' must be omitted when absent; explicit null is not accepted.`, and `--doctor-request` now reports both top-level omission-legal `execution` and `formulaEnvironment` null violations in one report instead of stopping after the first one.
- Request doctor now batches independently provable blocking problems across request-default preflight, multiple malformed step payloads, and semantic validation while normal execution still stops at the first blocking failure.
- Nested request-shape diagnostics now keep `location.jsonPath` pinned to the offending value itself, including step envelope, selector target, and payload-shape errors, instead of collapsing failures onto a broader parent object.
- Authored unsupported formulas such as `LAMBDA` and `LET` now classify as `UNSUPPORTED_FORMULA_CONSTRUCT` instead of `INVALID_FORMULA`, and assertion and save-as I/O failures now return recovery guidance that matches the actual cause.

## [0.69.0] - 2026-06-14

### Changed
- Extended the structural-governance stack beyond handwritten Java: root `check` now runs `verifyControlPlaneShape`, which scans repository-owned shell gates, Kotlin build-logic, the release protocol, and the public changelog ledger against expiring reviewed budgets from `gradle/control-plane-shape-policy.tsv` so the repo-governing control plane cannot drift outside the same no-god-file ratchet model as product code.
- Rotated the public release ledger into two owned surfaces: root `CHANGELOG.md` now carries the unreleased stream plus recent releases only, while older release history lives in `docs/CHANGELOG_ARCHIVE.md` so release-time governance tightens around the live operator-facing ledger instead of broadening the control-plane budget whenever the cumulative archive grows.
- Tightened the forbidden tagged-union and god-record enforcement so the build now inspects named nested record/class variants as well as direct top-level declarations, closing the blind spot around the sealed-interface-with-nested-record style GridGrind uses for most domain surfaces.
- Split the packaged CLI discovery and help surface across narrower role-owned seams: identity commands, example/task discovery, protocol-catalog output, trailing-argument validation, and help-section rendering now live on dedicated helpers instead of one broad catalog-command implementation.
- Hardened the release protocol around worktree-driven publication: the documented flow now tells operators to archive older changelog history before widening the live release ledger, and to delete temporary bootstrap branches and bootstrap manifests once the primary checkout has been reconciled back to the published `main` state.

### Fixed
- Finished the OOXML encryption, custom-XML, and grouped table-report hard-break migration across the remaining Jazzer and parity verification surfaces, including invariant checks, promoted test fixtures, and the remaining support tests, so the regression and replay stack now validates the live sealed DTO model instead of stale flat constructors.
- Aligned invalid-request-shape reporting across the CLI doctor, runtime problem surface, and JSON codec layer: missing required root fields and explicit `null` placeholders now classify as `INVALID_REQUEST_SHAPE`, persist-workbook collision reporting no longer dereferences absent save-as paths while building public diagnostics, and the promoted Jazzer protocol-request replay metadata now refreshes to the same decode-outcome truth instead of preserving stale `INVALID_REQUEST` expectations.
- Hardened deterministic OOXML artifact persistence: the package-copy helper now validates its target path explicitly, and deterministic ZIP-package rewrites now clean their temporary output artifact before rethrowing any rewrite failure.
- Repaired the Jazzer workbook IO seam after the explicit write-disposition hard break: replay and round-trip support now save through `WorkbookArtifactWriteDisposition.REPLACE_EXISTING` instead of calling the removed two-argument persistence API.
- Routed default CLI failure reports to stderr instead of stdout, so bare invocation and other transport-level argument failures no longer masquerade as first-class primary payloads on the success channel.
- Standardized the packaged discovery contract around `requestFileName` plus `requiredWorkspacePaths`, and realigned the release verifier, operator guidance, and public docs to that explicit example/task portability surface instead of carrying forward stale `suggestedRequestPath` and `requiredPaths` terminology.
- Made the Docker runtime cache layout arbitrary-user-safe: the image now points `HOME` and `XDG_CACHE_HOME` at writable tmp-backed directories so signature-line and other font-backed authoring flows stay silent under `docker run --user <uid>:<gid>` instead of leaking Fontconfig cache warnings on stderr.

[Unreleased]: https://github.com/resoltico/GridGrind/compare/v0.81.0...HEAD
[0.81.0]: https://github.com/resoltico/GridGrind/compare/v0.80.0...v0.81.0
[0.80.0]: https://github.com/resoltico/GridGrind/compare/v0.79.0...v0.80.0
[0.79.0]: https://github.com/resoltico/GridGrind/compare/v0.78.0...v0.79.0
[0.78.0]: https://github.com/resoltico/GridGrind/compare/v0.77.0...v0.78.0
[0.77.0]: https://github.com/resoltico/GridGrind/compare/v0.76.0...v0.77.0
[0.76.0]: https://github.com/resoltico/GridGrind/compare/v0.75.0...v0.76.0
[0.75.0]: https://github.com/resoltico/GridGrind/compare/v0.74.0...v0.75.0
[0.74.0]: https://github.com/resoltico/GridGrind/compare/v0.73.0...v0.74.0
[0.73.0]: https://github.com/resoltico/GridGrind/compare/v0.72.0...v0.73.0
[0.72.0]: https://github.com/resoltico/GridGrind/compare/v0.71.0...v0.72.0
[0.71.0]: https://github.com/resoltico/GridGrind/compare/v0.70.0...v0.71.0
[0.70.0]: https://github.com/resoltico/GridGrind/compare/v0.69.0...v0.70.0
[0.69.0]: https://github.com/resoltico/GridGrind/compare/v0.68.0...v0.69.0
