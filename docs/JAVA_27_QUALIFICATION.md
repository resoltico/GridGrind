# Java 27 foundations qualification

The runs and artifact hashes below describe historical qualification snapshots from
before the independent audit corrections. The audit found that the source bundle for
`b388ebd1` predates the generator ordering change and the final text of this ledger.
Treat its verified artifact hashes and runtime results as evidence for that snapshot.
Verification receipts for the audit follow-up live alongside the new local artifacts
outside the frozen source archive.

The approved handoff uses baseline `b63cb870ddb7370785d9882d5b59abbaefc9cca7`.
The checkout and upstream main matched that commit before edits. The last published stable
release was `v0.78.0` on 2026-11-17. All seven handoff checksums matched. The managed JDK
tuple remains Eclipse Temurin `27.0.1.1+4`.

## Repeatable checks

- Use `python3 -B -m unittest discover -s release_tooling/tests` for the release-control,
  bytecode, staging and artifact-binding controls.
- Use `./check.sh --offline --continue` after populating the Gradle cache from the
  locked graph. The check runs native public isolation and lifetime tests, the portable
  workbooks and codecs, documentation and architecture assurance, fuzz replay and delivery
  builds. Use `./gradlew containerTest` and `./gradlew devcontainerTest` for the separate
  container checks.
- Use `./gradlew :cli:qualifyNamedCli --info --args='recipe materialize CUSTOM_XML --workspace /path/to/absent-workspace'`
  on a qualified host filesystem. The task explicitly includes the automatic Commons Math
  module and selects the full POI schema module. Its companion task
  `qualifyNamedCliWithoutNativeAccess` must refuse that publication. The executable JAR and
  classpath launcher scripts grant unnamed-module access for the CLI publication primitive.
  The named-module task grants only `dev.erst.gridgrind.cli`. The two Java denial switches
  apply during qualification.
- Use `python3 -B -m release_tooling.java27_qualification prepare /path/to/absent-fixtures` and
  `python3 -B -m release_tooling.java27_qualification measure /path/to/fixtures /path/to/absent-report /path/to/java --jar baseline /path/to/baseline.jar --jar delivery /path/to/delivery.jar`.
  Use a fresh prepared directory and a separate report directory. Measurement validates the
  inputs and stages read-only fixture data in a new private workspace for each trial, with a
  create-only streaming destination. Trial order rotates and each trial launches a new process.
  Timings use monotonic elapsed time, median and nearest-rank p95. Peak process RSS comes from
  the platform's time command. A separate sample records GC and heap diagnostics. The runner
  compares response evidence and extracted workbook-part hashes. Standalone JARs are copied
  and hashed before the first trial. SIGINT and SIGTERM stop the trial process group and reap
  its timing process before removing trial and artifact workspaces. The runner exits with
  the original signal status. An uncatchable termination such as SIGKILL can leave a live
  trial group and its workspace.
- For constrained Linux measurements, mount the prepared inputs read-only and use the exact
  candidate JAR. Keep Python and GNU time in a separate test image derived from the retained
  application image. Record the test and parent image identities, JDK identity and effective
  cgroup limits. Use explicit Docker caps such as `--cpus=2 --memory=768m --memory-swap=768m`
  with the same settings for each artifact. Record emulation separately from native execution.
- An optional AOT trial trains the delivery JAR with the synthetic full-XSSF read and
  `-XX:AOTCacheOutput=/path/to/cache.aot`. Keep the same JDK, heap, processors, artifact path and
  denial flags as the measurement. Add `--jar aot /path/to/delivery.jar --cache /path/to/cache.aot`
  to the measurement command. It uses required mode for the last variant. A cache comparison
  keeps the original JAR and cache paths recorded by HotSpot. The runner checks their metadata
  and digests before and after use and records the cache digest in the report. Keep these
  files stable during qualification. Collect separate `-Xlog:aot*=info,class+load=info` evidence. The decision threshold is at least 10% improvement
  in both median and p95 for static doctor and full XSSF, with no meaningful regression on the
  other workloads.
- Keep JFR recordings local and bounded. Use a clean subprocess environment, synthetic
  workbooks and a synthetic startup marker. Record JVM information, initial properties and
  environment, class loads and allocation samples. Check that the marker is present with
  `-XX:FlightRecorderOptions:redact-key=none,redact-argument=none` and absent when the selected
  key and argument filters are enabled. Treat any workbook or file metadata in enabled events
  according to the test data's sensitivity.
- Follow the [candidate procedure](RELEASING.md) for the actual protected-main prepare and
  independent QA identities. Local build, source and OCI verification does not create that pair.

## Issue ledger

| Finding | Evidence and implementation |
| --- | --- |
| F1. Stale Java 26 delivery predicate | The baseline bundle contains 2,196 project classes and 57 capsule classes, all major 71. The old verifier stopped on a capsule target check. The replacement verifies both owners from the Gradle target and refuses absent, malformed, old, wrong and preview headers. |
| F2. Unbounded authority read | The old binding used `Files.readAllBytes`. The JSON boundary now enforces 16 MiB for arrays and actual stream bytes. The first excess byte has its own typed location. The measured synthetic authorities and the checked-in usage are far smaller than the limit. Neither the per-request nor snapshot budget sets this limit. |
| F3. Grant-only stdin | Baseline run and doctor reached `RESOLVE_INPUTS` and reported blank cell text for a grant-owned standard-input selector because the request reader had drained stdin. Both now refuse the channel conflict before secret and scratch qualification. |
| F4. Reference cleanup | The old writer deleted all unmatched Markdown pages. The new named tooling module uses the generated header as deletion authority. The examples writer writes only registry-owned names. |
| F5. Extra JAR dependencies | Contributor and borrowed-image tests had an unconditional Shadow dependency. Only local application-image tests need the producer. Assembly and borrowed smoke consume the verified staged bytes. |
| F6. Response handling | Run now executes through one admitted path and uses the caller-selected output transport for the result. The reservation still precedes execution and still preserves the established result when publication falls back to stdout. The existing pre-execution generic I/O envelopes for stdout and a reserved response are retained. |
| F7. Build input drift | The source collector and runtime staging share the input inventory. Release verification refuses missing or changed recipe/legal files. The contributor CI filter includes the build and staging changes. |
| F8. PIT adapter diagnostic | The [project issue](https://github.com/resoltico/GridGrind/issues/234) and [upstream release issue](https://github.com/szpak/gradle-pitest-plugin/issues/406) are open. Stable upstream 1.19.0 still precedes the merged fix. The deliberate generic test-fixture compiler warning remains visible. |
| Named-module Boot Layer | Gradle's inferred path left Commons Math on the classpath. The boot layer refused the missing automatic module. The qualification task now uses a complete module path with the full schema artifact. |
| ZIP normalization failure | A duplicate-entry fixture opens as input and fails at `ZipOutputStream.putNextEntry`. Malformed UTF-8 entry comments fail while opening the input ZIP. Normalization cleans its own temp output on failure and preserves the primary cause if cleanup also fails. |
| Generated input ordering | A combined Gradle invocation could schedule JSON tests ahead of reference generation after the move. Generated-file verifiers and their Gradle consumers now run after generation when both tasks are selected. |
| Container fixture entry point | The first strict container suite sent signing fixture key generation to the CLI because the new Java entry point replaced keytool. The fixture now applies strict options only to application JVMs and runs keytool through the shared workspace mount. |
| CLI stdin guidance | Help previously said that omitting the request option reads stdin. The packaged command refused that invocation. Help now documents the explicit `--request -` route and the file request needed for stdin payloads. |
| Active fuzz startup | The exact bounded release fuzz command failed on the baseline before launching JQF because Gradle left its configured stdout null. The wrapper now detects instrumentation output on Gradle’s console by default. The same bounded task passed after the repair. |
| Attestation positive and negative controls | An OCI export without a tag produced empty attestation subjects and was rejected. With the production tag arguments the scanner and provenance statements named the selected platform manifests. The verifier retains its subject check and also binds the staged build parameters. |

## macOS measurement and launcher evidence

The comparison used macOS 27.2.1 on ARM64, Eclipse Temurin 27.0.1.1+4, a 64 MiB initial
heap, 512 MiB maximum heap and two JVM-visible processors. It used 12 alternating cold
processes per variant and workload. The fixture set included a 12 KiB workbook and a synthetic
streaming workbook with 1,203 verified rows. The paired response and workbook-part checks
passed. The delivery measurement used JAR SHA-256
`333668e14cf8367ee5baa8d65d704485988bc174d7043b44b260df81423c6cec`.
The later lint review changed resource closure in the internal canonical-plan test entry and
produced a new retained JAR for release and OCI checks. Each cell below shows median / p95 milliseconds, followed by median peak RSS in MiB.

| Workload and observed backend | Baseline | Delivery | Delivery with mapped cache |
| --- | ---: | ---: | ---: |
| Structured version | 367 / 450 (95) | 391 / 441 (95) | 196 / 271 (96) |
| Static doctor | 619 / 682 (137) | 470 / 520 (101) | 276 / 331 (105) |
| Full workbook (FULL_XSSF) | 1855 / 3922 (238) | 1713 / 2916 (196) | 1200 / 2479 (178) |
| Event read (EVENT_READ) | 785 / 888 (246) | 731 / 797 (204) | 524 / 550 (180) |
| Streaming publication (STREAMING_WRITE) | 4870 / 11413 (475) | 5040 / 8017 (471) | 4804 / 7970 (464) |

The 40,861,696-byte cache mapped application classes such as
`App` and `GridGrindEngine` from shared objects. The native provider entry was defined by
the invocation loader. HotSpot reported that the archived module graph and CDS heap were
disabled. Each of the 60 cache-enabled measurements delivered three HotSpot error lines on
stdout before the unchanged JSON payload. Required mode refused a stale application class path.
Automatic mode ran that stale-cache control with a fallback after logging the mismatch.

The bounded JFR run of the retained JAR recorded full-XSSF execution, class loading and
allocations. The synthetic startup marker appeared three times with redaction disabled and
zero times with the selected filters. These recordings were kept local.

On macOS, the installed launcher and executable JAR materialized the native recipe under
both denial flags. The executable JAR refused an existing workspace. The named module succeeded
with the CLI module grant and refused publication with the grant removed. The standalone
embedding JVM used both denial flags without a native-access grant and completed 13 consecutive
full-XSSF invocations under Turkish locale and the Pacific/Auckland time zone. The independent
reflective final-write control succeeded with allowance and failed with `IllegalAccessException`
under denial.

## Local acceptance evidence

- The clean, locked `check.sh --offline --continue` run discovered 3,301 tests with zero
  failures or errors. Three filesystem assumptions skipped on APFS. Two apply to aliases
  that remain unresolved on case-sensitive storage. The third applies to native filenames
  that cannot round-trip through UTF-8. The 20 public native tests and the realm lifetime
  test ran. After the active-fuzz repair, build-logic tests, fuzz replay, formatting and
  documentation passed again. That repair left the application JAR byte-identical.
- Python release-control discovery ran 149 tests with zero failures or skips. The bounded
  active fuzz task ran with its Java 27 agent and passed. The bounded PIT control generated
  one mutation and killed it.
- A packed control without the provider capsule list still ran static doctor and wrote a
  refused run’s requested response with no grant, secrets or scratch acquisition. No
  provider loader appeared in either class-load trace. A bound invocation using the same
  control JAR failed. Both commands reported the first excess authority byte at 16,777,216
  through `READ_AUTHORITY`.
- The versioned local artifact `0.0.827` has SHA-256
  `e65ee4a65529b6da08c63915fae53a3b5bbb4e8d08ba153d8dafe1690cd4d942`.
  The verifier checked its 2,199 project classes, 57 repair classes, 27 source units,
  2,569 publisher-class comparisons, legal bytes and both launcher archives. The later
  AOT and JFR probes on this retained artifact confirmed the same stdout and marker outcomes.
- The retained application OCI index
  `sha256:fba387938610cbf0494fb40fc16ebe23d51dfb561bbb84c508685270daddf209`
  passed SPDX and SLSA checks. Its AMD64 and ARM64 images independently returned the
  retained JAR digest. The local Docker import and re-export preserved all 47 graph
  blobs. Independent copies with an absent or corrupted config blob were refused.
- The source-only contributor suite passed. The reference tooling ran without the CLI
  and engine runtime. Its module path compiled a JSON dependency and rejected a CLI
  dependency. Verification refused an obsolete owned page, regeneration removed it,
  and a handwritten sibling survived both modes.

### Historical versioned artifact at b388ebd1

After the stdin help and container fixture corrections, the clean check passed again.
The generator ordering correction was exercised separately by scheduling the readers
before the writers on the command line and checking that the resolved graph ran both
writers first. Formatting, reference verification and documentation tests passed.

The `0.0.827` JAR hash for that snapshot is
`f2c3a87ec496eb5d6a4f7b6dac19b3692c73d5260b82e7cf334c492557e020bc`.
Its launcher ZIP and TAR both contain these bytes. Both platform manifests of OCI index
`sha256:2374cc6061e8a7587c634699c5d5b3537a201ab3d4feac72f80e711b65f051c6` returned this digest from the image filesystem.
The selected image manifests, SPDX inventory and retained build provenance were checked.

That JAR and its AOT trial were measured again on the same fixtures, with 12 cold
trials per variant. Local acceptance jobs were running during this comparison. The table
shows median / p95 milliseconds, followed by median peak RSS in MiB in parentheses.

| Workload and observed backend | Baseline | Delivery | Delivery with mapped cache |
| --- | ---: | ---: | ---: |
| Structured version | 483 / 819 (95) | 449 / 881 (95) | 244 / 372 (96) |
| Static doctor | 919 / 1067 (127) | 709 / 876 (102) | 420 / 528 (105) |
| Full workbook (FULL_XSSF) | 1490 / 2139 (251) | 1394 / 2102 (195) | 1020 / 1816 (179) |
| Event read (EVENT_READ) | 1339 / 1960 (215) | 1293 / 1537 (207) | 854 / 1281 (174) |
| Streaming publication (STREAMING_WRITE) | 9952 / 28046 (421) | 9932 / 15980 (418) | 10526 / 35028 (416) |

The returned JSON evidence and workbook-part hashes matched after accounting for the
separately recorded AOT startup lines. All 60 cache-enabled trials of this JAR still
wrote JVM errors to stdout. The release packaging excludes the cache. JFR startup data
for the retained JAR again showed three raw marker occurrences and zero redacted ones.

The final Docker store re-export preserved all 48 blobs of the retained index. The
corresponding-source collector verified 72 Ubuntu source tuples and 250 manifest
payloads. It reused downloads authenticated by a fresh index after the first serial
download proved slow. Both source-image platform layers contained the verified
archives with the expected hashes. The local source image index is
`sha256:4d3a9659971afe6c0cc83a5b6fd971dba16842ea1d1cd4c308cfa6815d9b68dd`.

The final ARM64 and AMD64 borrowed-image suites each passed all six tests with the
application producer absent.
On the emulated AMD64 image, the signed and encrypted workbook passed on a bounded
retry with the standard timeout. An independent run also wrote, reopened and verified
its signature. An earlier recipe launch and a crypto reopen timed out during concurrent
local work. Strict named-module and embedding checks ran against both Linux architectures
in Docker Desktop, alongside the macOS checks.

The complete borrowed-image retry on emulated AMD64 also passed with its original
subprocess timeout. The earlier failed receipts remain part of the local test evidence.
Physical AMD64 qualification and the hosted protected-main prepare and independent QA
pair remain unverified.

## Independent audit corrections

- A packaged baseline-to-delivery comparison reproduced a plan-only stdin precedence
  regression. Run now reports the plan conflict before reserving a response or reading
  authority. Doctor reports the plan conflict before bound qualification, and both
  commands check grant-only payload conflicts after bounded authority parsing.
- A writerless FIFO reproduced a blocking authority open. A regular-file qualification
  now precedes the CLI open and preserves the supported host symlink policy.
- Source and persistence guidance comes from the same core variant metadata as the
  catalog and schemas. Help, the catalog note and the hyperlink schema likewise use
  one core declaration for workbook-relative file hyperlinks.
