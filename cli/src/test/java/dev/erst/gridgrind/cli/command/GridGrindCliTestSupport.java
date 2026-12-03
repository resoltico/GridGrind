package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;

import dev.erst.gridgrind.cli.render.GridGrindCliJson;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestInputContext;
import dev.erst.gridgrind.core.result.CommandError;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Objects;

/** Shared inherited helpers for CLI integration tests. */
@SuppressWarnings("PMD.AbstractClassWithoutAbstractMethod")
public abstract class GridGrindCliTestSupport {
  protected GridGrindCliTestSupport() {}

  protected static String requestJson(String sourceJson, String persistenceJson, String stepsJson) {
    return requestJson(
        sourceJson,
        persistenceJson,
        defaultExecutionJson(),
        emptyFormulaEnvironmentJson(),
        stepsJson);
  }

  protected static String minimalRequestJson(
      String sourceJson, String persistenceJson, String stepsJson) {
    return """
    {
      "protocolVersion": 1,
      "source": %s,
      "persistence": %s,
      "steps": %s
    }
    """
        .formatted(sourceJson, persistenceJson, stepsJson);
  }

  protected static String requestJson(
      String sourceJson,
      String persistenceJson,
      String executionJson,
      String formulaEnvironmentJson,
      String stepsJson) {
    return """
    {
      "protocolVersion": 1,
      "source": %s,
      "persistence": %s,
      "execution": %s,
      "formulaEnvironment": %s,
      "steps": %s
    }
    """
        .formatted(sourceJson, persistenceJson, executionJson, formulaEnvironmentJson, stepsJson);
  }

  protected static String requestJsonWithPlanId(
      String planId,
      String sourceJson,
      String persistenceJson,
      String executionJson,
      String formulaEnvironmentJson,
      String stepsJson) {
    return """
    {
      "protocolVersion": 1,
      "planId": "%s",
      "source": %s,
      "persistence": %s,
      "execution": %s,
      "formulaEnvironment": %s,
      "steps": %s
    }
    """
        .formatted(
            planId, sourceJson, persistenceJson, executionJson, formulaEnvironmentJson, stepsJson);
  }

  protected static String defaultExecutionJson() {
    return executionJson("NORMAL", "DO_NOT_CALCULATE", false);
  }

  protected static String verboseExecutionJson() {
    return executionJson("VERBOSE", "DO_NOT_CALCULATE", false);
  }

  protected static String evaluateAllExecutionJson() {
    return executionJson("NORMAL", "EVALUATE_ALL", false);
  }

  protected static String executionJson(
      String journalLevel, String calculationStrategy, boolean markRecalculateOnOpen) {
    return """
    {
      "mode": {"type": "FULL_XSSF"},
      "journal": { "level": "%s" },
      "calculation": {
        "strategy": { "type": "%s" },
        "markRecalculateOnOpen": %s
      }
    }
    """
        .formatted(journalLevel, calculationStrategy, markRecalculateOnOpen);
  }

  protected static String emptyFormulaEnvironmentJson() {
    return """
    {
      "externalWorkbooks": [],
      "missingWorkbookPolicy": "ERROR",
      "udfToolpacks": []
    }
    """;
  }

  protected static String[] stdinExecutionArguments(String... trailingArguments)
      throws IOException {
    Path workspace = Files.createTempDirectory("gridgrind-cli-failure-stdin-");
    java.util.List<String> arguments =
        new java.util.ArrayList<>(
            java.util.List.of("run", "--request", "-", "--execution-root", workspace.toString()));
    if (!java.util.Arrays.asList(trailingArguments).contains("--grant")) {
      // Intake/control tests get a real document with no file reads, operations or publication.
      Path grant = CliGrantFixtureSupport.noPublication(java.util.List.of());
      arguments.addAll(java.util.List.of("--grant", grant.toString()));
    }
    arguments.addAll(java.util.List.of(trailingArguments));
    String[] args = arguments.toArray(String[]::new);
    return args;
  }

  protected static ProblemContext.ParseArguments parseArgumentsContext(
      WorkbookResult.Failure failure) {
    return assertInstanceOf(ProblemContext.ParseArguments.class, failure.problem().context());
  }

  protected static ProblemContext.ParseArguments parseArgumentsContext(RequestDoctorReport report) {
    return assertInstanceOf(
        ProblemContext.ParseArguments.class, report.primaryProblem().orElseThrow().context());
  }

  protected static ProblemContext.ParseArguments parseArgumentsContext(CommandError diagnostic) {
    return assertInstanceOf(
        ProblemContext.ParseArguments.class, diagnostic.primaryProblem().context());
  }

  protected static RequestInputContext requestIntakeContext(WorkbookResult.Failure failure) {
    return assertInstanceOf(RequestInputContext.class, failure.problem().context());
  }

  protected static RequestInputContext requestIntakeContext(RequestDoctorReport report) {
    return assertInstanceOf(
        RequestInputContext.class, report.primaryProblem().orElseThrow().context());
  }

  protected static RequestInputContext requestIntakeContext(CommandError diagnostic) {
    return assertInstanceOf(RequestInputContext.class, diagnostic.primaryProblem().context());
  }

  protected static ProblemContext.ResolveInputs resolveInputsContext(RequestDoctorReport report) {
    return assertInstanceOf(
        ProblemContext.ResolveInputs.class, report.primaryProblem().orElseThrow().context());
  }

  protected static ProblemContext.OpenWorkbook openWorkbookContext(RequestDoctorReport report) {
    return assertInstanceOf(
        ProblemContext.OpenWorkbook.class, report.primaryProblem().orElseThrow().context());
  }

  protected static ProblemContext.ExecuteRequest executeRequestContext(
      WorkbookResult.Failure failure) {
    return assertInstanceOf(ProblemContext.ExecuteRequest.class, failure.problem().context());
  }

  protected static ProblemContext.WriteResponse writeResponseContext(
      WorkbookResult.Failure failure) {
    return assertInstanceOf(ProblemContext.WriteResponse.class, failure.problem().context());
  }

  protected static ProblemContext.WriteResponse writeResponseContext(RequestDoctorReport report) {
    return assertInstanceOf(
        ProblemContext.WriteResponse.class, report.primaryProblem().orElseThrow().context());
  }

  protected static ProblemContext.WriteResponse writeResponseContext(CommandError diagnostic) {
    return assertInstanceOf(
        ProblemContext.WriteResponse.class, diagnostic.primaryProblem().context());
  }

  protected static ProblemContext.ExecuteStep executeStepContext(WorkbookResult.Failure failure) {
    return assertInstanceOf(ProblemContext.ExecuteStep.class, failure.problem().context());
  }

  protected static CommandError commandError(byte[] bytes) throws IOException {
    return GridGrindCliJson.readBytes(bytes, CommandError.class);
  }

  /** Reads one {@link CommandError} from stdout without asserting anything about stderr. */
  protected static CommandError commandErrorOnStdout(ByteArrayOutputStream stdout)
      throws IOException {
    Objects.requireNonNull(stdout, "stdout must not be null");
    return GridGrindCliJson.readBytes(stdout.toByteArray(), CommandError.class);
  }

  /**
   * Reads a {@link CommandError} from stdout and asserts that stderr stayed empty.
   *
   * <p>Use this helper in every test that expects a CLI diagnostic with no {@code --response} path
   * configured. It encodes the current routing contract — structured JSON on stdout, nothing on
   * stderr — in a single call so individual tests cannot forget either half.
   */
  protected static CommandError commandErrorOnStdout(
      ByteArrayOutputStream stdout, ByteArrayOutputStream stderr) throws IOException {
    assertEquals(
        "",
        stderr.toString(StandardCharsets.UTF_8),
        "stderr must be empty when a command error is routed to stdout");
    return GridGrindCliJson.readBytes(stdout.toByteArray(), CommandError.class);
  }

  protected static WorkbookResult response(
      ByteArrayOutputStream stdout, ByteArrayOutputStream stderr) throws IOException {
    return GridGrindJson.readWorkbookResult(nonEmptyPayload(stdout, stderr));
  }

  protected static RequestDoctorReport doctorReport(
      ByteArrayOutputStream stdout, ByteArrayOutputStream stderr) throws IOException {
    return GridGrindJson.readRequestDoctorReport(nonEmptyPayload(stdout, stderr));
  }

  private static byte[] nonEmptyPayload(
      ByteArrayOutputStream primary, ByteArrayOutputStream secondary) {
    Objects.requireNonNull(primary, "primary must not be null");
    Objects.requireNonNull(secondary, "secondary must not be null");
    byte[] primaryBytes = primary.toByteArray();
    if (primaryBytes.length > 0) {
      return primaryBytes;
    }
    return secondary.toByteArray();
  }

  /** ByteArrayInputStream that records whether {@code close()} was called. */
  protected static final class TrackingInputStream extends ByteArrayInputStream {
    private boolean closed;

    TrackingInputStream(byte[] bytes) {
      super(bytes);
    }

    @Override
    public void close() throws IOException {
      closed = true;
      super.close();
    }

    boolean closed() {
      return closed;
    }
  }

  static dev.erst.gridgrind.core.result.ExecutionProgressEvent readProgressEvent(String line) {
    try {
      return dev.erst.gridgrind.cli.render.GridGrindCliJson.readBytes(
          line.getBytes(java.nio.charset.StandardCharsets.UTF_8),
          dev.erst.gridgrind.core.result.ExecutionProgressEvent.class);
    } catch (java.io.IOException exception) {
      throw new java.io.UncheckedIOException(exception);
    }
  }
}
