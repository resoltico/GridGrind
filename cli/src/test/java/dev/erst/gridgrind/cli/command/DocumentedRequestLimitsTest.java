package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;
import static org.junit.jupiter.params.provider.Arguments.arguments;

import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.stream.Stream;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;

/** Checks documented request refusals through the public CLI and wire format. */
class DocumentedRequestLimitsTest extends GridGrindCliTestSupport {
  private static final String SHEET =
      """
      {"type":"SHEET_BY_NAME","name":"Limits"}
      """;
  private static final String CELL =
      """
      {"type":"CELL_BY_ADDRESS","sheetName":"Limits","address":"A1"}
      """;
  private static final String RANGE =
      """
      {"type":"RANGE_BY_RANGE","sheetName":"Limits","range":"A1:B2"}
      """;

  @TempDir Path workspace;

  @ParameterizedTest(name = "{0}")
  @MethodSource("invalidRequests")
  void reportsTheDocumentedReason(String limit, String step, String reason) throws IOException {
    assertDoctorReason(
        limit,
        minimalRequestJson("{\"type\":\"NEW\"}", "{\"type\":\"NONE\"}", "[" + step + "]"),
        reason);
  }

  @Test
  void rejectsAForbiddenFunctionInTheUdfTemplate() throws IOException {
    assertDoctorReason(
        "LIM-034",
        """
        {"protocolVersion":2,"source":{"type":"NEW"},"persistence":{"type":"NONE"},
         "formulaEnvironment":{"udfToolpacks":[{"name":"Limits","functions":[
           {"name":"READ_VALUE","minimumArgumentCount":0,"maximumArgumentCount":0,"formulaTemplate":"DDE()"}
         ]}]},"steps":[]}
        """,
        "must not use the DDE function");
  }

  private void assertDoctorReason(String limit, String request, String reason) throws IOException {
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int status =
        new GridGrindCli()
            .run(
                new String[] {"doctor", "--request", "-", "--execution-root", workspace.toString()},
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);
    assertEquals(1, status, limit);
    var problem = doctorReport(stdout, stderr).primaryProblem().orElseThrow();
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, problem.code(), problem.message());
    assertTrue(problem.message().contains(reason), problem.message());
  }

  private static Stream<Arguments> invalidRequests() {
    return Stream.of(
        arguments(
            "LIM-004",
            action(
                """
                {"type":"COLUMN_BAND_SPAN","sheetName":"Limits","firstColumnIndex":0,"lastColumnIndex":0}
                """,
                """
                {"type":"SET_COLUMN_WIDTH","widthCharacters":256}
                """),
            "Excel column width limit"),
        arguments(
            "LIM-005",
            action(
                """
                {"type":"ROW_BAND_SPAN","sheetName":"Limits","firstRowIndex":0,"lastRowIndex":0}
                """,
                """
                {"type":"SET_ROW_HEIGHT","heightPoints":410}
                """),
            "Excel row height limit"),
        arguments(
            "LIM-006A",
            """
            {"stepId":"bad id","target":{"type":"SHEET_BY_NAME","name":"Limits"},"action":{"type":"ENSURE_SHEET"}}
            """,
            "stepId must match"),
        arguments("LIM-007 empty", readCells("[]"), "addresses must not be empty"),
        arguments(
            "LIM-007 duplicate",
            readCells("[\"A1\",\"A1\"]"),
            "addresses must not contain duplicates"),
        arguments(
            "LIM-022",
            action(
                SHEET,
                """
                {"type":"SET_SHEET_ZOOM","zoomPercent":401}
                """),
            "zoomPercent must be between 10 and 400"),
        arguments(
            "LIM-023",
            action(
                CELL,
                """
                {"type":"SET_CELL","value":{"type":"FORMULA","value":{"type":"INLINE","text":"DDE()"}}}
                """),
            "must not use the DDE function"),
        arguments(
            "LIM-033",
            action(
                SHEET,
                """
                {"type":"SET_CHART","chart":{"name":"Chart",
                  "anchor":{"type":"TWO_CELL","from":{"columnIndex":0,"rowIndex":0,"dx":0,"dy":0},
                    "to":{"columnIndex":1,"rowIndex":1,"dx":0,"dy":0},"behavior":"MOVE_AND_RESIZE"},
                  "title":{"type":"FORMULA","formula":"DDE()"},"legend":{"type":"HIDDEN"},
                  "displayBlanksAs":"GAP","plotOnlyVisibleCells":false,"plots":[]}}
                """),
            "must not use the DDE function"),
        arguments(
            "LIM-027",
            action(
                RANGE,
                """
                {"type":"SET_ARRAY_FORMULA","formula":{"source":{"type":"INLINE","text":"DDE()"}}}
                """),
            "must not use the DDE function"),
        arguments(
            "LIM-028",
            action(
                CELL,
                """
                {"type":"SET_HYPERLINK","target":{"type":"URL","target":"gopher://example.invalid/test"}}
                """),
            "scheme"),
        arguments(
            "LIM-032",
            action(
                """
                {"type":"NAMED_RANGE_WORKBOOK_SCOPE","name":"Input"}
                """,
                """
                {"type":"SET_NAMED_RANGE","name":"Input","scope":{"type":"WORKBOOK"},"target":{"type":"FORMULA","formula":"DDE()"}}
                """),
            "must not use the DDE function"),
        arguments(
            "LIM-040",
            action(
                RANGE,
                """
                {"type":"SET_DATA_VALIDATION","validation":{"rule":{"type":"EXPLICIT_LIST","values":["%s"]}}}
                """
                    .formatted("x".repeat(256))),
            "values must serialize to at most 255 characters"),
        arguments(
            "LIM-051",
            action(
                CELL,
                """
                {"type":"SET_CELL","value":{"type":"DATE","value":"1899-12-31"}}
                """),
            "DATE must be between 1900-01-01 and 9999-12-31"));
  }

  @ParameterizedTest(name = "{0}")
  @MethodSource("structuralEdits")
  void reportsWhyAPlanCannotMoveAnAuthoredStructure(
      String limit, String operation, String seed, String edit, String expectedMessage)
      throws IOException {
    var steps =
        """
        [{"stepId":"ensure","target":{"type":"SHEET_BY_NAME","name":"Limits"},"action":{"type":"ENSURE_SHEET"}},
        {"stepId":"row","target":{"type":"CELL_BY_ADDRESS","sheetName":"Limits","address":"A1"},
         "action":{"type":"SET_CELL","value":{"type":"NUMBER","value":1}}},
        %s,%s]
        """
            .formatted(seed, edit);
    Path request =
        Files.writeString(
            workspace.resolve("request.json"),
            minimalRequestJson("{\"type\":\"NEW\"}", "{\"type\":\"NONE\"}", steps));
    Path grant =
        Files.writeString(
            workspace.resolve("grant.json"),
            """
               {"protocolVersion":2,"maxInputSnapshotBytes":0,"readableResources":[],
            "operationIds":["ENSURE_SHEET","SET_CELL","%s","DELETE_ROWS"],"targetAuthority":{"type":"WORKBOOK_WIDE"},
                "publicationAuthority":{"type":"NONE"},"allowedSecretReferences":[],"acceptancePolicy":{"type":"MINIMUM_ONLY"}}
            """
                .formatted(operation));
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int status =
        new GridGrindCli()
            .run(
                new String[] {"run", "--request", request.toString(), "--grant", grant.toString()},
                java.io.InputStream.nullInputStream(),
                stdout,
                stderr);
    assertEquals(1, status, limit);
    var failure =
        org.junit.jupiter.api.Assertions.assertInstanceOf(
            dev.erst.gridgrind.core.result.WorkbookResult.Failure.class, response(stdout, stderr));
    assertEquals(
        GridGrindProblemCode.INVALID_REQUEST,
        failure.problem().code(),
        failure.problem().message());
    assertTrue(failure.problem().message().contains(expectedMessage), failure.problem().message());
  }

  private static Stream<Arguments> structuralEdits() {
    String delete =
        """
        {"stepId":"delete","target":{"type":"ROW_BAND_SPAN","sheetName":"Limits","firstRowIndex":0,"lastRowIndex":0},
         "action":{"type":"DELETE_ROWS"}}
        """;
    return Stream.of(
        arguments(
            "LIM-016",
            "SET_DATA_VALIDATION",
            """
            {"stepId":"validation","target":{"type":"RANGE_BY_RANGE","sheetName":"Limits","range":"A1:B2"},
             "action":{"type":"SET_DATA_VALIDATION","validation":{"rule":{"type":"EXPLICIT_LIST","values":["x"]}}}}
            """,
            delete,
            "cannot move data validation"),
        arguments(
            "LIM-018",
            "SET_NAMED_RANGE",
            """
            {"stepId":"name","target":{"type":"NAMED_RANGE_WORKBOOK_SCOPE","name":"Input"},
             "action":{"type":"SET_NAMED_RANGE","name":"Input","scope":{"type":"WORKBOOK"},
                       "target":{"type":"RANGE","sheetName":"Limits","range":"A1:B2"}}}
            """,
            delete,
            "cannot move named range 'Input'"));
  }

  private static String action(String target, String action) {
    return """
    {"stepId":"limited","target":%s,"action":%s}
    """
        .formatted(target, action);
  }

  private static String readCells(String addresses) {
    return """
    {"stepId":"limited","target":{"type":"CELL_BY_ADDRESSES","sheetName":"Limits","addresses":%s},"query":{"type":"GET_CELLS"}}
    """
        .formatted(addresses);
  }
}
