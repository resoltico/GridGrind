package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.plan.WorkbookInspectionResult;
import dev.erst.gridgrind.core.result.ExecutionJournal;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.core.semantics.ExecutionConventions;
import dev.erst.gridgrind.engine.poi.NativeInvocationContext;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Exercises stored-spelling precedence through public scoped and plural selectors. */
class ScopedDefinedNameResolutionTest {
  @TempDir Path root;

  @Test
  void resolvesExactWorkbookNameAndUniqueLocalFallbackAndJournalsTheirStoredSpellings()
      throws IOException {
    fixture();
    var result =
        assertInstanceOf(
            WorkbookResult.Success.class,
            run(
                """
                {"stepId":"global","target":{"type":"NAMED_RANGE_WORKBOOK_SCOPE","name":"Stats"},
                  "query":{"type":"GET_NAMED_RANGES"}},
                {"stepId":"local","target":{"type":"NAMED_RANGE_SHEET_SCOPE","name":"STATS","sheetName":"data"},
                  "query":{"type":"GET_NAMED_RANGES"}},
                {"stepId":"plural","target":{"type":"NAMED_RANGE_BY_NAME","name":"Stats"},
                  "query":{"type":"GET_NAMED_RANGES"}}
                """));
    assertEquals(List.of("Stats"), names(result, 0));
    assertEquals(List.of("Stats"), names(result, 1));
    assertEquals(List.of("Stats", "Stats"), names(result, 2));
    assertEquals(
        List.of(new ExecutionJournal.Target("NAMED_RANGE", "Workbook-scoped named range Stats")),
        result.journal().steps().getFirst().resolvedTargets());
    assertEquals(
        List.of(new ExecutionJournal.Target("NAMED_RANGE", "Sheet-scoped named range Data!Stats")),
        result.journal().steps().get(1).resolvedTargets());
  }

  @Test
  void refusesAmbiguousFallbackAndUsesEmptyPresenceEvidenceForAbsentName() throws IOException {
    fixture();
    var ambiguous =
        assertInstanceOf(
            WorkbookResult.Failure.class,
            run(
                """
                {"stepId":"read","target":{"type":"NAMED_RANGE_WORKBOOK_SCOPE","name":"STATS"},
                  "query":{"type":"GET_NAMED_RANGES"}}
                """));
    assertTrue(ambiguous.problem().message().contains("Ambiguous"), ambiguous.problem().message());
    var absent =
        assertInstanceOf(
            WorkbookResult.Success.class,
            run(
                """
                {"stepId":"absent","target":{"type":"NAMED_RANGE_WORKBOOK_SCOPE","name":"Missing"},
                  "assertion":{"type":"EXPECT_NAMED_RANGE_ABSENT"}}
                """));
    assertEquals(List.of(), absent.journal().steps().getFirst().resolvedTargets());
  }

  private void fixture() throws IOException {
    try (var workbook = new XSSFWorkbook();
        var output = Files.newOutputStream(root.resolve("input.xlsx"))) {
      workbook.createSheet("Data");
      name(workbook, -1, "Stats", "Data!$A$1");
      name(workbook, -1, "ſtats", "Data!$A$2");
      name(workbook, 0, "Stats", "Data!$A$3");
      workbook.write(output);
    }
  }

  private static void name(XSSFWorkbook workbook, int scope, String spelling, String reference) {
    var name = workbook.createName();
    name.setSheetIndex(scope);
    name.setNameName(spelling);
    name.setRefersToFormula(reference);
  }

  private static List<String> names(WorkbookResult.Success result, int index) {
    return assertInstanceOf(
            WorkbookInspectionResult.NamedRangesResult.class, result.inspections().get(index))
        .namedRanges()
        .stream()
        .map(name -> name.name().value())
        .toList();
  }

  private WorkbookResult run(String steps) throws IOException {
    var request =
        GridGrindJson.readRequest(
            """
            {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
             "persistence":{"type":"NONE"},"steps":[%s]}
            """
                .formatted(steps));
    return ExecutionContextFixtureSupport.execute(
        new DefaultGridGrindRequestExecutor(
            NativeInvocationContext.enterOwned(ExecutionConventions.STANDARD)),
        request,
        root);
  }
}
