package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.*;

import dev.erst.gridgrind.core.model.value.CellValue;
import dev.erst.gridgrind.core.plan.SheetInspectionResult;
import dev.erst.gridgrind.core.plan.WorkbookAssetInspectionResult;
import dev.erst.gridgrind.core.plan.WorkbookInspectionResult;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.result.CommandError;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.core.result.WorkbookResults;
import dev.erst.gridgrind.core.result.WorkbookSummary;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Optional;
import java.util.concurrent.atomic.AtomicReference;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

/** Execution and transport integration tests for GridGrindCli command-line invocation. */
class GridGrindCliTest extends GridGrindCliTestSupport {
  @ParameterizedTest
  @org.junit.jupiter.params.provider.ValueSource(strings = {"run", "doctor"})
  void existingSecretsProviderFileIsAnInvalidArgument(String command) throws IOException {
    Path request = Files.createTempFile("gridgrind-secrets-request-", ".json");
    Files.writeString(request, requestJson("{\"type\":\"NEW\"}", "{\"type\":\"NONE\"}", "[]"));
    Path provider = Files.createTempFile("gridgrind-secrets-provider-", ".txt");
    var stdout = new ByteArrayOutputStream();
    int status =
        new GridGrindCli()
            .run(
                new String[] {
                  command,
                  "--request",
                  request.toString(),
                  "--secrets-provider",
                  provider.toString()
                },
                InputStream.nullInputStream(),
                stdout,
                new ByteArrayOutputStream());
    CommandError response = commandError(stdout.toByteArray());
    assertEquals(2, status);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, response.problems().getFirst().code());
  }

  @Test
  void exhaustedHeapAfterAdmissionHasFailedResultAndResourceResolution() throws IOException {
    Path request = Files.createTempFile("gridgrind-heap-request-", ".json");
    Files.writeString(request, requestJson("{\"type\":\"NEW\"}", "{\"type\":\"NONE\"}", "[]"));
    Path grant = CliGrantFixtureSupport.noPublication(List.of());
    var stdout = new ByteArrayOutputStream();
    int status =
        GridGrindCli.forTesting((ignored, bindings, progress) ->
                dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure(
                    new OutOfMemoryError("private allocation state")))
            .run(
                new String[] {"run", "--request", request.toString(), "--grant", grant.toString()},
                InputStream.nullInputStream(),
                stdout,
                new ByteArrayOutputStream());
    WorkbookResult.Failure response =
        assertInstanceOf(
            WorkbookResult.Failure.class, GridGrindJson.readWorkbookResult(stdout.toByteArray()));
    assertEquals(1, status);
    assertEquals(GridGrindProblemCode.HEAP_EXHAUSTED, response.problem().code());
    assertTrue(response.problem().resolution().contains("EVENT_READ"));
    assertTrue(response.problem().resolution().contains("JDK_JAVA_OPTIONS"));
    assertFalse(response.problem().message().contains("private allocation state"));
  }

  @Test
  void unexpectedErrorAfterAdmissionIsFailedWithSanitizedCause() throws IOException {
    Path request = Files.createTempFile("gridgrind-error-request-", ".json");
    Files.writeString(request, requestJson("{\"type\":\"NEW\"}", "{\"type\":\"NONE\"}", "[]"));
    Path grant = CliGrantFixtureSupport.noPublication(List.of());
    var stdout = new ByteArrayOutputStream();
    int status =
        GridGrindCli.forTesting((ignored, bindings, progress) ->
                dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure(
                    new AssertionError("private runtime detail")))
            .run(
                new String[] {"run", "--request", request.toString(), "--grant", grant.toString()},
                InputStream.nullInputStream(),
                stdout,
                new ByteArrayOutputStream());
    WorkbookResult.Failure response =
        assertInstanceOf(
            WorkbookResult.Failure.class, GridGrindJson.readWorkbookResult(stdout.toByteArray()));
    assertEquals(1, status);
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, response.problem().code());
    assertEquals(
        Optional.of(AssertionError.class.getName()),
        response.problem().causes().getFirst().exceptionType());
    assertTrue(response.problem().causes().getFirst().frame().isPresent());
    assertFalse(response.problem().message().contains("private runtime detail"));
  }

  /**
   * Keeps the historical inner-class name stable so incremental test builds do not retain a stale
   * {@code GridGrindCliTest$TrackingInputStream.class} from before the support extraction.
   */
  @SuppressWarnings("unused")
  private static final class TrackingInputStream extends ByteArrayInputStream {
    private boolean closed;

    private TrackingInputStream(byte[] bytes) {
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

  @ParameterizedTest
  @CsvSource({"--help,help", "-h,help", "--version,version"})
  void conventionalPrimaryFlagsKeepCanonicalStructuredEnvelopes(String flag, String canonical)
      throws IOException {
    var json = tools.jackson.databind.json.JsonMapper.builder().build();
    var expected = new ByteArrayOutputStream();
    var observed = new ByteArrayOutputStream();
    var cli = new GridGrindCli();
    assertEquals(
        0,
        cli.run(
            new String[] {canonical, "--format", "structured"},
            InputStream.nullInputStream(),
            expected));
    assertEquals(
        0,
        cli.run(
            new String[] {flag, "--format", "structured"},
            InputStream.nullInputStream(),
            observed));
    assertArrayEquals(expected.toByteArray(), observed.toByteArray());
    assertEquals(canonical, json.readTree(observed.toByteArray()).path("command").asString());
  }

  @ParameterizedTest
  @CsvSource({
    "--version,version,extra",
    "--version,version,--details",
    "--help,help,extra",
    "-h,help,extra"
  })
  void conventionalPrimaryFlagsKeepCanonicalRefusals(String flag, String canonical, String invalid)
      throws IOException {
    var expected = new ByteArrayOutputStream();
    var observed = new ByteArrayOutputStream();
    var cli = new GridGrindCli();
    assertEquals(
        2, cli.run(new String[] {canonical, invalid}, InputStream.nullInputStream(), expected));
    assertEquals(2, cli.run(new String[] {flag, invalid}, InputStream.nullInputStream(), observed));
    assertArrayEquals(expected.toByteArray(), observed.toByteArray());
  }

  @Test
  void doctorWritesDeniedStepTargetInTheResponse(@org.junit.jupiter.api.io.TempDir Path workspace)
      throws IOException {
    Path request =
        Files.writeString(
            workspace.resolve("request.json"),
            minimalRequestJson(
                "{\"type\":\"NEW\"}",
                "{\"type\":\"NONE\"}",
                """
                [{"stepId":"create-budget","target":{"type":"SHEET_BY_NAME","name":"Budget"},
                  "action":{"type":"ENSURE_SHEET"}}]
                """));
    var stdout = new ByteArrayOutputStream();
    assertEquals(
        1,
        new GridGrindCli()
            .run(
                new String[] {
                  "doctor",
                  "--request",
                  request.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(List.of()).toString()
                },
                InputStream.nullInputStream(),
                stdout));
    var report = GridGrindJson.readRequestDoctorReport(stdout.toByteArray());
    var context =
        assertInstanceOf(ProblemContext.ValidateStep.class, report.problems().getFirst().context());
    assertEquals("create-budget", context.step().stepId().value());
    assertEquals("ENSURE_SHEET", context.step().stepType());
    assertEquals(
        new dev.erst.gridgrind.core.plan.SheetSelector.ByName(
            new dev.erst.gridgrind.core.vocabulary.SheetName("Budget")),
        context.target());
  }

  @Test
  void readsJsonRequestFromStdinAndWritesJsonResponse() throws IOException {
    String request =
        requestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            evaluateAllExecutionJson(),
            emptyFormulaEnvironmentJson(),
            """
            [
              { "stepId": "ensure-budget", "target": { "type": "SHEET_BY_NAME", "name": "Budget" }, "action": { "type": "ENSURE_SHEET" } },
              { "stepId": "append-header", "target": { "type": "SHEET_BY_NAME", "name": "Budget" }, "action": { "type": "APPEND_ROW", "values": { "type": "TYPED", "cells": [
                { "type": "TEXT", "value": { "type": "INLINE", "text": "Item" } },
                { "type": "TEXT", "value": { "type": "INLINE", "text": "Amount" } }
              ] } } },
              { "stepId": "append-hosting", "target": { "type": "SHEET_BY_NAME", "name": "Budget" }, "action": { "type": "APPEND_ROW", "values": { "type": "TYPED", "cells": [
                { "type": "TEXT", "value": { "type": "INLINE", "text": "Hosting" } },
                { "type": "NUMBER", "value": 49.0 }
              ] } } },
              { "stepId": "set-total", "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Budget", "address": "B3" }, "action": { "type": "SET_CELL", "value": { "type": "FORMULA", "value": { "type": "INLINE", "text": "SUM(B2:B2)" } } } },
              { "stepId": "workbook", "target": { "type": "WORKBOOK_CURRENT" }, "query": { "type": "GET_WORKBOOK_SUMMARY" } },
              { "stepId": "cells", "target": { "type": "CELL_BY_ADDRESSES", "sheetName": "Budget", "addresses": ["A1", "B3"] }, "query": { "type": "GET_CELLS", "projection": { "facets": ["VALUE", "FORMULA"] } } }
            ]
            """);

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    Path grantPath =
        CliGrantFixtureSupport.noPublication(
            List.of("ENSURE_SHEET", "APPEND_ROW", "SET_CELL", "GET_WORKBOOK_SUMMARY", "GET_CELLS"));
    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--grant", grantPath.toString()),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout);

    WorkbookResult response = GridGrindJson.readWorkbookResult(stdout.toByteArray());

    assertEquals(0, exitCode);
    assertInstanceOf(WorkbookResult.Success.class, response);
    WorkbookResult.Success success = (WorkbookResult.Success) response;
    assertEquals(List.of(), success.warnings());
    WorkbookSummary workbook =
        ((WorkbookInspectionResult.WorkbookSummaryResult) success.inspections().get(0)).workbook();
    assertEquals("Budget", workbook.sheetNames().get(0).value());
    SheetInspectionResult.CellsResult cells =
        (SheetInspectionResult.CellsResult) success.inspections().get(1);
    dev.erst.gridgrind.core.model.value.CellReport.FormulaReport b3Cell =
        (dev.erst.gridgrind.core.model.value.CellReport.FormulaReport) cells.cells().get(1);
    assertEquals("SUM(B2:B2)", b3Cell.formula().orElseThrow());
    assertEquals(
        49.0, assertInstanceOf(CellValue.NumberValue.class, b3Cell.value().orElseThrow()).value());
  }

  @Test
  void executionResponsesAreCompactByDefaultAndIndentedWithPretty() throws IOException {
    String request = requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]");
    Path grantPath = CliGrantFixtureSupport.noPublication(List.of());

    ByteArrayOutputStream compactStdout = new ByteArrayOutputStream();
    int compactExitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--grant", grantPath.toString()),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                compactStdout);

    ByteArrayOutputStream prettyStdout = new ByteArrayOutputStream();
    int prettyExitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--pretty", "--grant", grantPath.toString()),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                prettyStdout);

    assertEquals(0, compactExitCode, compactStdout.toString(StandardCharsets.UTF_8));
    assertEquals(0, prettyExitCode, prettyStdout.toString(StandardCharsets.UTF_8));
    assertInstanceOf(
        WorkbookResult.Success.class,
        GridGrindJson.readWorkbookResult(compactStdout.toByteArray()));
    assertInstanceOf(
        WorkbookResult.Success.class, GridGrindJson.readWorkbookResult(prettyStdout.toByteArray()));
    assertEquals(1L, compactStdout.toString(StandardCharsets.UTF_8).lines().count());
    assertTrue(prettyStdout.toString(StandardCharsets.UTF_8).startsWith("{\n"));
    assertTrue(prettyStdout.toString(StandardCharsets.UTF_8).contains("\n  \"status\" : "));
  }

  @Test
  void rejectsStandardInputAuthoredValuesWhenRequestAlsoUsesStdin() throws IOException {
    String request =
        requestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            """
            [
              { "stepId": "ensure-budget", "target": { "type": "SHEET_BY_NAME", "name": "Budget" }, "action": { "type": "ENSURE_SHEET" } },
              {
                "stepId": "set-title",
                "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Budget", "address": "A1" },
                "action": {
                  "type": "SET_CELL",
                  "value": {
                    "type": "TEXT",
                    "value": { "type": "STANDARD_INPUT" }
                  }
                }
              }
            ]
            """);

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);
    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(java.util.Optional.of("--request"), parseArgumentsContext(failure).argumentName());
    assertTrue(failure.primaryProblem().message().contains("STANDARD_INPUT"));
  }

  @Test
  void bindsStandardInputToSourceBackedValuesWhenRequestComesFromFile() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-stdin-request-", ".json");
    Files.writeString(
        requestPath,
        requestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            """
            [
              { "stepId": "ensure-budget", "target": { "type": "SHEET_BY_NAME", "name": "Budget" }, "action": { "type": "ENSURE_SHEET" } },
              {
                "stepId": "set-title",
                "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Budget", "address": "A1" },
                "action": {
                  "type": "SET_CELL",
                  "value": {
                    "type": "TEXT",
                    "value": { "type": "STANDARD_INPUT" }
                  }
                }
              },
              {
                "stepId": "cells",
                "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Budget", "address": "A1" },
                "query": { "type": "GET_CELLS" }
              }
            ]
            """),
        StandardCharsets.UTF_8);

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    Path grantPath =
        CliGrantFixtureSupport.noPublicationWithStandardInput(
            List.of("ENSURE_SHEET", "SET_CELL", "GET_CELLS"));
    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run", "--request", requestPath.toString(), "--grant", grantPath.toString()
                },
                new ByteArrayInputStream("Quarterly Budget".getBytes(StandardCharsets.UTF_8)),
                stdout);

    WorkbookResult.Success success =
        assertInstanceOf(
            WorkbookResult.Success.class, GridGrindJson.readWorkbookResult(stdout.toByteArray()));
    SheetInspectionResult.CellsResult cells =
        assertInstanceOf(SheetInspectionResult.CellsResult.class, success.inspections().getFirst());
    dev.erst.gridgrind.core.model.value.CellReport.TextReport a1 =
        assertInstanceOf(
            dev.erst.gridgrind.core.model.value.CellReport.TextReport.class,
            cells.cells().getFirst());
    assertEquals(0, exitCode);
    assertEquals(
        "Quarterly Budget",
        a1.value().map(dev.erst.gridgrind.core.model.value.CellValue.Text::value).orElseThrow());
  }

  @Test
  void passesExplicitTempRootIntoExecutionBindings(@org.junit.jupiter.api.io.TempDir Path workspace)
      throws IOException {
    Path requestPath = workspace.resolve("request.json");
    Path customTempRoot = workspace.resolve("custom-scratch");
    Files.createDirectories(customTempRoot);
    AtomicReference<Path> observedTempRoot = new AtomicReference<>();
    Files.writeString(
        requestPath, requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]"));

    int exitCode =
        GridGrindCli.forTesting(
                (request, bindings, sink) -> {
                  observedTempRoot.set(bindings.tempRoot());
                  return WorkbookResults.success(List.of(), List.of(), List.of());
                })
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--temp-root",
                  customTempRoot.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(List.of()).toString()
                },
                InputStream.nullInputStream(),
                new ByteArrayOutputStream());

    assertEquals(0, exitCode);
    assertEquals(customTempRoot.toAbsolutePath().normalize(), observedTempRoot.get().getParent());
    assertTrue(Files.notExists(observedTempRoot.get()));
    assertTrue(Files.isDirectory(customTempRoot.toAbsolutePath().normalize()));
    try (var retained = Files.list(customTempRoot)) {
      assertTrue(retained.findAny().isEmpty());
    }
  }

  @Test
  void rejectsTempRootThatIsNotADirectoryBeforeReadingRequest() throws IOException {
    Path workspace = Files.createTempDirectory("gridgrind-cli-temp-root-failure-");
    Path requestPath = workspace.resolve("request.json");
    Path occupiedFile = workspace.resolve("occupied-temp-root");
    Files.writeString(
        requestPath, requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]"));
    Files.writeString(occupiedFile, "not a directory");
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--temp-root",
                  occupiedFile.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                InputStream.nullInputStream(),
                stdout,
                stderr);

    CommandError failure = commandError(stdout.toByteArray());
    assertEquals(2, exitCode);
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindProblemCode.INVALID_ARGUMENTS,
        failure.primaryProblem().code());
  }

  @Test
  void verboseExecutionStreamsStructuredProgressToStderr() throws IOException {
    String request =
        requestJsonWithPlanId(
            "ledger-audit",
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            verboseExecutionJson(),
            emptyFormulaEnvironmentJson(),
            """
            [
              { "stepId": "ensure-ledger", "target": { "type": "SHEET_BY_NAME", "name": "Ledger" }, "action": { "type": "ENSURE_SHEET" } },
              { "stepId": "summary", "target": { "type": "WORKBOOK_CURRENT" }, "query": { "type": "GET_WORKBOOK_SUMMARY" } }
            ]
            """);

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path grantPath =
        CliGrantFixtureSupport.noPublication(List.of("ENSURE_SHEET", "GET_WORKBOOK_SUMMARY"));
    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--grant", grantPath.toString()),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    WorkbookResult.Success success =
        assertInstanceOf(
            WorkbookResult.Success.class, GridGrindJson.readWorkbookResult(stdout.toByteArray()));

    assertEquals(0, exitCode);
    assertEquals("ledger-audit", success.planId().orElseThrow().value());
    assertTrue(
        stderr
            .toString(StandardCharsets.UTF_8)
            .lines()
            .map(GridGrindCliTestSupport::readProgressEvent)
            .anyMatch(event ->
                event
                    .stepId()
                    .map(dev.erst.gridgrind.core.vocabulary.StepId::value)
                    .equals(Optional.of("ensure-ledger"))),
        "verbose execution must stream a step-scoped progress event to stderr");
    assertFalse(
        stdout.toString(StandardCharsets.UTF_8).contains("\"events\""),
        "the primary response must not duplicate live progress events");
  }

  @Test
  void returnsStructuredJsonErrorForInvalidRequest() throws IOException {
    String request =
        requestJson(
            "{ \"type\": \"EXISTING\", \"path\": \"does-not-exist.xlsx\" }",
            "{ \"type\": \"NONE\" }",
            "[]");

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path workspace = Files.createTempDirectory("gridgrind-cli-missing-source-");
    Path grantPath =
        CliGrantFixtureSupport.noPublication(
            List.of(), List.of(workspace.resolve("does-not-exist.xlsx")));
    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "-",
                  "--execution-root",
                  workspace.toString(),
                  "--grant",
                  grantPath.toString()
                },
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    WorkbookResult response = response(stdout, stderr);

    assertEquals(1, exitCode);
    assertInstanceOf(WorkbookResult.Failure.class, response);
    WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
    assertEquals(GridGrindProblemCode.WORKBOOK_NOT_FOUND, failure.problem().code());
    assertEquals("OPEN_WORKBOOK", failure.problem().context().type());
    assertTrue(failure.problem().message().contains("Workbook does not exist"));
  }

  @Test
  void reportsInvalidSheetCharactersDuringRequestRead() throws IOException {
    String request =
        requestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            """
            [
              { "stepId": "ensure-bad-sheet", "target": { "type": "SHEET_BY_NAME", "name": "Bad:Name" }, "action": { "type": "ENSURE_SHEET" } }
            ]
            """);

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(
        java.util.Optional.of("steps[0].target.name"), requestIntakeContext(failure).jsonPath());
    assertTrue(failure.primaryProblem().message().contains("invalid Excel character ':'"));
  }

  @Test
  void acceptsExplicitSetTableRequestsWithShowTotalsRowFalse() throws IOException {
    String request =
        requestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            """
            [
                { "stepId": "ensure-dispatch", "target": { "type": "SHEET_BY_NAME", "name": "Dispatch" }, "action": { "type": "ENSURE_SHEET" } },
                {
                  "stepId": "seed-dispatch",
                  "target": { "type": "RANGE_BY_RANGE", "sheetName": "Dispatch", "range": "A1:B3" },
                  "action": {
                    "type": "SET_RANGE",
                    "rows": {
                      "type": "TYPED",
                      "cells": [
                        [
                          { "type": "TEXT", "value": { "type": "INLINE", "text": "Owner" } },
                          { "type": "TEXT", "value": { "type": "INLINE", "text": "Task" } }
                        ],
                        [
                          { "type": "TEXT", "value": { "type": "INLINE", "text": "Ada" } },
                          { "type": "TEXT", "value": { "type": "INLINE", "text": "Onboarding" } }
                        ],
                        [
                          { "type": "TEXT", "value": { "type": "INLINE", "text": "Lin" } },
                          { "type": "TEXT", "value": { "type": "INLINE", "text": "Badge run" } }
                        ]
                      ]
                    }
                  }
                },
                {
                  "stepId": "set-dispatch-table",
                  "target": { "type": "TABLE_BY_NAME_ON_SHEET", "name": "DispatchQueue", "sheetName": "Dispatch" },
                  "action": {
                    "type": "SET_TABLE",
                    "table": {
                      "name": "DispatchQueue",
                      "sheetName": "Dispatch",
                      "range": "A1:B3",
                      "showTotalsRow": false,
                      "hasAutofilter": true,
                      "style": { "type": "NONE" },
                      "comment": { "type": "INLINE", "text": "" },
                      "published": false,
                      "insertRow": false,
                      "insertRowShift": false,
                      "headerRowCellStyle": "",
                      "dataCellStyle": "",
                      "totalsRowCellStyle": "",
                      "columns": []
                    }
                  }
                },
                { "stepId": "tables", "target": { "type": "TABLE_ALL" }, "query": { "type": "GET_TABLES" } }
              ]
            """);

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    Path grantPath =
        CliGrantFixtureSupport.noPublication(
            List.of("ENSURE_SHEET", "SET_RANGE", "SET_TABLE", "GET_TABLES"));
    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--grant", grantPath.toString()),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout);

    WorkbookResult response = GridGrindJson.readWorkbookResult(stdout.toByteArray());

    assertEquals(0, exitCode);
    assertInstanceOf(WorkbookResult.Success.class, response);
    WorkbookResult.Success success = (WorkbookResult.Success) response;
    WorkbookAssetInspectionResult.TablesResult tables =
        (WorkbookAssetInspectionResult.TablesResult) success.inspections().getFirst();
    assertEquals(1, tables.tables().size());
    assertEquals(0, tables.tables().getFirst().structure().totalsRowCount());
  }

  @Test
  void readsJsonRequestFromFileAndWritesJsonResponseToFile() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-request-", ".json");
    Path responsePath =
        Files.createTempDirectory("gridgrind-response-").resolve("nested").resolve("response.json");
    Files.createDirectories(responsePath.getParent());

    Files.writeString(
        requestPath,
        requestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            """
            [
              { "stepId": "ensure-budget", "target": { "type": "SHEET_BY_NAME", "name": "Budget" }, "action": { "type": "ENSURE_SHEET" } },
              { "stepId": "workbook", "target": { "type": "WORKBOOK_CURRENT" }, "query": { "type": "GET_WORKBOOK_SUMMARY" } }
            ]
            """));

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path grantPath =
        CliGrantFixtureSupport.noPublication(List.of("ENSURE_SHEET", "GET_WORKBOOK_SUMMARY"));
    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--response",
                  responsePath.toString(),
                  "--grant",
                  grantPath.toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    WorkbookResult response = GridGrindJson.readWorkbookResult(Files.readAllBytes(responsePath));

    assertEquals(0, exitCode);
    assertEquals(0, stdout.size());
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertInstanceOf(WorkbookResult.Success.class, response);
    WorkbookResult.Success success = (WorkbookResult.Success) response;
    assertEquals(
        List.of("Budget"),
        ((WorkbookInspectionResult.WorkbookSummaryResult) success.inspections().getFirst())
            .workbook().sheetNames().stream()
                .map(dev.erst.gridgrind.core.vocabulary.WireString::value)
                .toList());
  }

  @Test
  void encryptedFileRequestsDoNotLeaveRequestDirectoryScratchResidue() throws IOException {
    Path repoRoot = locateRepoRoot();
    Path requestDirectory = Files.createTempDirectory("gridgrind-encrypted-request-");
    Path assetDirectory =
        Files.createDirectories(requestDirectory.resolve("package-security-assets"));
    Files.copy(
        repoRoot
            .resolve("examples")
            .resolve("package-security-assets")
            .resolve("gridgrind-package-security.xlsx"),
        assetDirectory.resolve("gridgrind-package-security.xlsx"));
    Path requestPath = requestDirectory.resolve("package-security-inspect-request.json");
    Files.writeString(
        requestPath,
        Files.readString(
            repoRoot.resolve("examples").resolve("package-security-inspect-request.json")));

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path secretsProvider = Files.createDirectory(requestDirectory.resolve("secrets-provider"));
    Files.writeString(secretsProvider.resolve("source-open-password"), "GridGrind-2026");
    Path grantPath =
        CliGrantFixtureSupport.noPublication(
            List.of("GET_PACKAGE_SECURITY", "GET_CELLS"),
            List.of(assetDirectory.resolve("gridgrind-package-security.xlsx")),
            List.of(new dev.erst.gridgrind.core.source.SecretReference("source-open-password")));
    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--grant",
                  grantPath.toString(),
                  "--secrets-provider",
                  secretsProvider.toString()
                },
                InputStream.nullInputStream(),
                stdout,
                stderr);

    WorkbookResult.Success response =
        assertInstanceOf(
            WorkbookResult.Success.class, GridGrindJson.readWorkbookResult(stdout.toByteArray()));

    assertEquals(0, exitCode);
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertFalse(response.inspections().isEmpty());
    assertFalse(Files.exists(requestDirectory.resolve(".gridgrind")));
  }

  @org.junit.jupiter.params.ParameterizedTest
  @org.junit.jupiter.params.provider.ValueSource(strings = {"run", "doctor"})
  void missingProviderLeafIsOperationalAndCannotBecomeAResponse(
      String command, @org.junit.jupiter.api.io.TempDir Path workspace) throws IOException {
    Path workbook = workspace.resolve("encrypted.xlsx");
    Files.copy(
        locateRepoRoot()
            .resolve("examples/package-security-assets/gridgrind-package-security.xlsx"),
        workbook);
    var secret = new dev.erst.gridgrind.core.source.SecretReference("source-open-password");
    Path request =
        Files.writeString(
            workspace.resolve("request.json"),
            requestJson(
                """
                {"type":"EXISTING","path":"encrypted.xlsx","security":{"passwordRef":{"id":"source-open-password"}}}
                """,
                "{ \"type\": \"NONE\" }",
                "[]"));
    Path provider = Files.createDirectory(workspace.resolve("provider"));
    Path leaf = provider.resolve(secret.id());
    Path grant =
        CliGrantFixtureSupport.noPublication(List.of(), List.of(workbook), List.of(secret));
    var cli = new GridGrindCli();
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    Path first = workspace.resolve("missing.json");
    assertEquals(
        1, invokeWithProvider(cli, command, request, provider, grant, first, stdout, stderr));
    assertEquals(0, stdout.size());
    assertEquals(0, stderr.size());
    String missing = Files.readString(first);
    assertTrue(missing.contains("\"code\":\"IO_ERROR\""), missing);
    assertFalse(missing.contains(provider.toString().replace("\\", "\\\\")));
    assertFalse(Files.exists(leaf));
    assertTrue(missing.contains("Unable to resolve secret reference " + secret.id()), missing);

    Path absentDirectory = workspace.resolve("absent-provider");
    Path directoryError = workspace.resolve("directory-error.json");
    assertEquals(
        1,
        invokeWithProvider(
            cli, command, request, absentDirectory, grant, directoryError, stdout, stderr));
    assertEquals(0, stdout.size());
    assertEquals(0, stderr.size());
    String directoryFailure = Files.readString(directoryError);
    assertTrue(directoryFailure.contains("\"code\":\"IO_ERROR\""), directoryFailure);
    assertTrue(
        directoryFailure.contains("Unable to open the secret-provider directory"),
        directoryFailure);
    assertTrue(
        directoryFailure.contains(absentDirectory.getFileName().toString()), directoryFailure);
    assertTrue(directoryFailure.contains("\"type\":\"EXECUTE_REQUEST\""), directoryFailure);
    assertFalse(directoryFailure.contains("Unable to resolve secret reference"), directoryFailure);
    assertFalse(Files.exists(absentDirectory));

    assertEquals(
        2, invokeWithProvider(cli, command, request, provider, grant, leaf, stdout, stderr));
    assertEquals(
        GridGrindProblemCode.INVALID_ARGUMENTS,
        commandErrorOnStdout(stdout, stderr).primaryProblem().code());
    assertFalse(Files.exists(leaf));

    Files.createDirectory(leaf);
    Path unreadable = workspace.resolve("unreadable.json");
    assertEquals(
        1, invokeWithProvider(cli, command, request, provider, grant, unreadable, stdout, stderr));
    assertTrue(Files.readString(unreadable).contains("\"code\":\"IO_ERROR\""));
    assertTrue(Files.isDirectory(leaf));
    Files.delete(leaf);

    String synthetic = "deliberately-wrong-fixture-value";
    Files.writeString(leaf, synthetic);
    Path wrong = workspace.resolve("wrong.json");
    assertEquals(
        1, invokeWithProvider(cli, command, request, provider, grant, wrong, stdout, stderr));
    String refused = Files.readString(wrong);
    assertTrue(refused.contains("\"code\":\"INVALID_WORKBOOK_PASSWORD\""), refused);
    assertFalse(refused.contains(synthetic));
    assertEquals(
        2, invokeWithProvider(cli, command, request, provider, grant, leaf, stdout, stderr));
    assertEquals(
        GridGrindProblemCode.INVALID_ARGUMENTS,
        commandErrorOnStdout(stdout, stderr).primaryProblem().code());
    assertFalse(stdout.toString(StandardCharsets.UTF_8).contains(synthetic));
    assertEquals(synthetic, Files.readString(leaf));
  }

  private static int invokeWithProvider(
      GridGrindCli cli,
      String command,
      Path request,
      Path provider,
      Path grant,
      Path response,
      ByteArrayOutputStream stdout,
      ByteArrayOutputStream stderr)
      throws IOException {
    stdout.reset();
    stderr.reset();
    return cli.run(
        new String[] {
          command,
          "--request",
          request.toString(),
          "--grant",
          grant.toString(),
          "--secrets-provider",
          provider.toString(),
          "--response",
          response.toString()
        },
        InputStream.nullInputStream(),
        stdout,
        stderr);
  }

  @Test
  void writesCommandErrorOnlyToTheResponsePathWhenExecutionIsRejectedBeforeItBegins()
      throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-invalid-request-", ".json");
    Path responsePath = Files.createTempFile("gridgrind-invalid-response-", ".json");
    Files.deleteIfExists(responsePath);
    Files.writeString(
        requestPath,
        requestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            """
            [
              {
                "stepId": "summary",
                "target": { "type": "WORKBOOK" },
                "query": { "type": "GET_WORKBOOK_SUMMARY" }
              }
            ]
            """));

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--response",
                  responsePath.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                InputStream.nullInputStream(),
                stdout,
                stderr);

    CommandError failure = commandError(Files.readAllBytes(responsePath));

    assertEquals(2, exitCode);
    assertEquals("", stdout.toString(StandardCharsets.UTF_8));
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertEquals(GridGrindProblemCode.INVALID_REQUEST_SHAPE, failure.primaryProblem().code());
    assertEquals(Optional.of("steps[0].target.type"), requestIntakeContext(failure).jsonPath());
  }

  private static Path locateRepoRoot() {
    Path current = Path.of("").toAbsolutePath().normalize();
    while (current != null && !Files.exists(current.resolve("gradle.properties"))) {
      current = current.getParent();
    }
    if (current == null) {
      throw new AssertionError("test must run inside the GridGrind repository");
    }
    return current;
  }
}
