package dev.erst.gridgrind.cli.command;

import static dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.result.WorkbookResult;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.util.List;
import org.junit.jupiter.api.Test;
import tools.jackson.databind.JsonNode;
import tools.jackson.databind.json.JsonMapper;

/** Focused stdout/stderr and formula-classification integration tests for executed responses. */
class GridGrindCliExecutionOutputTest extends GridGrindCliTestSupport {
  @Test
  void executedFailureResponsesStayOnStdoutWhenNoResponsePathIsConfigured() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    GridGrindCli cli =
        GridGrindCli.forTesting((request, bindings, sink) ->
            raiseInjectedFailure(new UnsupportedOperationException("boom")));
    Path grantPath = CliGrantFixtureSupport.noPublication(List.of());

    int exitCode =
        cli.run(
            stdinExecutionArguments("--grant", grantPath.toString()),
            new ByteArrayInputStream(
                requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                    .getBytes(StandardCharsets.UTF_8)),
            stdout,
            stderr);

    WorkbookResult response = response(stdout, stderr);

    assertEquals(1, exitCode);
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertInstanceOf(WorkbookResult.Failure.class, response);
    WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, failure.problem().code());
    assertEquals("EXECUTE_REQUEST", failure.problem().context().type());
  }

  @Test
  void executedAssertionFailuresStayOnStdoutWhenNoResponsePathIsConfigured() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path grantPath =
        CliGrantFixtureSupport.noPublication(
            List.of("ENSURE_SHEET", "SET_CELL", "EXPECT_CELL_VALUE"));

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--grant", grantPath.toString()),
                new ByteArrayInputStream(
                    assertionMismatchRequestJson("actual", "expected")
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    assertEquals(1, exitCode);
    assertTrue(stdout.size() > 0, "executed assertion failures must stay on stdout");
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));

    JsonNode response =
        JsonMapper.builder().build().readTree(new ByteArrayInputStream(stdout.toByteArray()));

    assertEquals("ASSERTION_FAILED", response.path("problem").path("code").asString());
    assertEquals("EXECUTE_STEP", response.path("problem").path("context").path("type").asString());
    assertEquals(
        "EXPECT_CELL_VALUE", response.path("assertions").get(0).path("assertionType").asString());
    assertEquals("assert-a1", response.path("assertions").get(0).path("stepId").asString());
    assertEquals("FAILED", response.path("assertions").get(0).path("status").asString());
  }

  @Test
  void classifiesInvalidFormulasAsFormulaErrors() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path grantPath = CliGrantFixtureSupport.noPublication(List.of("ENSURE_SHEET", "SET_CELL"));

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--grant", grantPath.toString()),
                new ByteArrayInputStream(
                    formulaRequestJson("SUM(", evaluateAllExecutionJson())
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    WorkbookResult response = response(stdout, stderr);

    assertEquals(1, exitCode);
    assertInstanceOf(WorkbookResult.Failure.class, response);
    WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
    assertEquals(GridGrindProblemCode.INVALID_FORMULA, failure.problem().code());
    assertEquals("EXECUTE_STEP", failure.problem().context().type());
    assertEquals(java.util.Optional.of("A1"), executeStepContext(failure).address());
    assertEquals(java.util.Optional.of("SUM("), executeStepContext(failure).formula());
  }

  @Test
  void classifiesUnsupportedAuthoredFormulaConstructsSeparately() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path grantPath = CliGrantFixtureSupport.noPublication(List.of("ENSURE_SHEET", "SET_CELL"));

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--grant", grantPath.toString()),
                new ByteArrayInputStream(
                    formulaRequestJson("LAMBDA(x,x+1)(2)", defaultExecutionJson())
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    WorkbookResult response = response(stdout, stderr);

    assertEquals(1, exitCode);
    assertInstanceOf(WorkbookResult.Failure.class, response);
    WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
    assertEquals(GridGrindProblemCode.UNSUPPORTED_FORMULA_CONSTRUCT, failure.problem().code());
    assertEquals("EXECUTE_STEP", failure.problem().context().type());
    assertEquals(java.util.Optional.of("A1"), executeStepContext(failure).address());
    assertEquals(java.util.Optional.of("LAMBDA(x,x+1)(2)"), executeStepContext(failure).formula());
  }

  private static String assertionMismatchRequestJson(String actualText, String expectedText) {
    return requestJson(
        "{ \"type\": \"NEW\" }",
        "{ \"type\": \"NONE\" }",
        defaultExecutionJson(),
        emptyFormulaEnvironmentJson(),
        """
        [
          { "stepId": "ensure-data", "target": { "type": "SHEET_BY_NAME", "name": "Data" }, "action": { "type": "ENSURE_SHEET" } },
          { "stepId": "set-a1", "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Data", "address": "A1" }, "action": { "type": "SET_CELL", "value": { "type": "TEXT", "value": { "type": "INLINE", "text": "%s" } } } },
          { "stepId": "assert-a1", "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Data", "address": "A1" }, "assertion": { "type": "EXPECT_CELL_VALUE", "expectedValue": { "type": "TEXT", "value": "%s" } } }
        ]
        """
            .formatted(actualText, expectedText));
  }

  private static String formulaRequestJson(String formula, String executionJson) {
    return requestJson(
        "{ \"type\": \"NEW\" }",
        "{ \"type\": \"NONE\" }",
        executionJson,
        emptyFormulaEnvironmentJson(),
        """
        [
          { "stepId": "ensure-data", "target": { "type": "SHEET_BY_NAME", "name": "Data" }, "action": { "type": "ENSURE_SHEET" } },
          { "stepId": "set-formula", "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Data", "address": "A1" }, "action": { "type": "SET_CELL", "value": { "type": "FORMULA", "value": { "type": "INLINE", "text": "%s" } } } }
        ]
        """
            .formatted(formula));
  }
}
