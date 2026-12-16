# Java 27 launch and performance qualification

Use the [pinned Java 27 toolchain](DEVELOPER.md#toolchain-and-dependencies). See the
[development checks](DEVELOPER.md#checks) for source verification. For exact
commands and workloads used in measurement, see the [qualification driver](../release_tooling/java27_qualification.py).

## Repeatable checks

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
