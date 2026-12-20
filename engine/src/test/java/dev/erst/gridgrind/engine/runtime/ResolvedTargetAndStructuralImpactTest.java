package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.result.ExecutionJournal;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.core.semantics.ExecutionConventions;
import dev.erst.gridgrind.engine.poi.NativeInvocationContext;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import org.apache.poi.openxml4j.opc.TargetMode;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

/** Checks binding evidence and structural refusals through ordinary execution. */
class ResolvedTargetAndStructuralImpactTest {
  @TempDir Path root;

  @Test
  void journalsThePhysicalCellForMutationInspectionAndAssertion() throws Exception {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Ledger");
      var header = sheet.createRow(0);
      header.createCell(0).setCellValue("Key");
      header.createCell(1).setCellValue("Amount");
      sheet.createRow(1).createCell(0).setCellValue("alpha");
      var table = sheet.createTable(new AreaReference("A1:B2", SpreadsheetVersion.EXCEL2007));
      table.setName("Transactions");
      table.setDisplayName("Transactions");
      write(workbook);
    }
    String target =
        """
        {"type":"TABLE_CELL_BY_COLUMN_NAME","columnName":"amount","row":{
          "type":"TABLE_ROW_BY_KEY_CELL","columnName":"key",
          "expectedValue":{"type":"TEXT","value":{"type":"INLINE","text":"alpha"}},
          "table":{"type":"TABLE_BY_NAME_ON_SHEET","name":"transactions","sheetName":"ledger"}}}
        """;
    var result =
        assertInstanceOf(
            WorkbookResult.Success.class,
            run(
                """
                {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
                 "persistence":{"type":"NONE"},"steps":[
                  {"stepId":"write","target":%s,"action":{"type":"SET_CELL","value":{"type":"NUMBER","value":42}}},
                  {"stepId":"read","target":%s,"query":{"type":"GET_CELLS"}},
                  {"stepId":"assert","target":%s,"assertion":{"type":"EXPECT_CELL_VALUE",
                     "expectedValue":{"type":"NUMBER","value":42}}}]}
                """
                    .formatted(target, target, target)));
    var cell = new ExecutionJournal.Target("CELL", "Cell Ledger!B2");
    assertEquals(
        List.of(List.of(cell), List.of(cell), List.of(cell)),
        result.journal().steps().stream().map(ExecutionJournal.Step::resolvedTargets).toList());
  }

  @Test
  void journalsTheStoredSheetBeforeAndAfterRename() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      workbook.createSheet("Ledger");
      write(workbook);
    }
    var result =
        assertInstanceOf(
            WorkbookResult.Success.class,
            run(
                """
                {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
                 "persistence":{"type":"NONE"},"steps":[
                  {"stepId":"rename","target":{"type":"SHEET_BY_NAME","name":"ledger"},
                   "action":{"type":"RENAME_SHEET","newSheetName":"Renamed"}},
                  {"stepId":"inspect","target":{"type":"SHEET_BY_NAME","name":"renamed"},
                   "query":{"type":"GET_SHEET_SUMMARY"}}]}
                """));
    assertEquals(
        List.of(new ExecutionJournal.Target("SHEET", "Sheet Ledger")),
        result.journal().steps().getFirst().resolvedTargets());
    assertEquals(
        List.of(new ExecutionJournal.Target("SHEET", "Sheet Renamed")),
        result.journal().steps().getLast().resolvedTargets());
  }

  @ParameterizedTest
  @ValueSource(
      strings = {"INSERT_ROWS", "RENAME_SHEET", "DELETE_SHEET", "MOVE_SHEET", "COPY_SHEET"})
  void refusesUnclassifiedIncomingRelationshipBeforePublishing(String operation) throws Exception {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Ledger");
      sheet.createRow(0).createCell(0).setCellValue("keep");
      var other = workbook.createSheet("Other");
      other
          .getPackagePart()
          .addRelationship(
              sheet.getPackagePart().getPartName(),
              TargetMode.INTERNAL,
              "urn:gridgrind:test:unknown-worksheet-dependency");
      write(workbook);
    }
    Path input = root.resolve("input.xlsx");
    Path output = Files.copy(input, root.resolve("existing.xlsx"));
    byte[] original = Files.readAllBytes(input);
    var result =
        assertInstanceOf(
            WorkbookResult.Failure.class,
            run(
                """
                {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
                 "persistence":{"type":"SAVE_AS","path":"existing.xlsx","ifExists":"REPLACE_EXISTING",
                   "security":{"encryption":{"type":"NONE"},"signature":{"type":"NONE"}}},
                 "steps":[{"stepId":"edit","target":%s,"action":{"type":"%s"%s}}]}
                """
                    .formatted(
                        structuralTarget(operation),
                        operation,
                        structuralArguments(operation, 1))));
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, result.problem().code());
    assertTrue(
        result.problem().message().contains("unknown-worksheet-dependency"),
        result.problem().message());
    assertArrayEquals(original, Files.readAllBytes(input));
    assertArrayEquals(original, Files.readAllBytes(output));
  }

  @Test
  void rewritesCrossSheetDocumentHyperlinkAndKeepsItsAnchorAndUnrelatedTarget() throws Exception {
    writeLinkedWorkbook();
    assertInstanceOf(
        WorkbookResult.Success.class,
        run(
            """
            {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
             "persistence":{"type":"SAVE_AS","path":"changed.xlsx","ifExists":"REJECT",
               "security":{"encryption":{"type":"NONE"},"signature":{"type":"NONE"}}},
             "steps":[{"stepId":"rename","target":{"type":"SHEET_BY_NAME","name":"Ledger"},
              "action":{"type":"RENAME_SHEET","newSheetName":"Renamed Data"}}]}
            """));
    try (var workbook = new XSSFWorkbook(root.resolve("changed.xlsx").toFile())) {
      var look = workbook.getSheet("Other");
      assertEquals("'Renamed Data'!A2", look.getHyperlink(0, 0).getCTHyperlink().getLocation());
      assertEquals("Other!A1", look.getHyperlink(0, 1).getCTHyperlink().getLocation());
      assertEquals("'Renamed Data'!A2", look.getRow(0).getCell(2).getCellFormula());
    }
  }

  @ParameterizedTest
  @ValueSource(strings = {"INSERT_ROWS", "DELETE_SHEET"})
  void refusesAffectedDocumentHyperlinksAndPreservesBothPaths(String operation) throws Exception {
    writeLinkedWorkbook();
    Path input = root.resolve("input.xlsx");
    Path output = Files.copy(input, root.resolve("existing.xlsx"));
    byte[] original = Files.readAllBytes(input);
    var result =
        assertInstanceOf(
            WorkbookResult.Failure.class,
            run(
                """
                {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
                 "persistence":{"type":"SAVE_AS","path":"existing.xlsx","ifExists":"REPLACE_EXISTING",
                   "security":{"encryption":{"type":"NONE"},"signature":{"type":"NONE"}}},
                 "steps":[{"stepId":"edit","target":%s,"action":{"type":"%s"}}]}
                """
                    .formatted(structuralTarget(operation), operation)));
    assertTrue(
        result.problem().message().contains("document hyperlink"), result.problem().message());
    assertArrayEquals(original, Files.readAllBytes(input));
    assertArrayEquals(original, Files.readAllBytes(output));
  }

  @ParameterizedTest
  @ValueSource(strings = {"DELETE_SHEET", "MOVE_SHEET", "COPY_SHEET", "INSERT_ROWS"})
  void refusesThreeDimensionalRangesWhenTheirMeaningMayChange(String operation) throws Exception {
    try (var workbook = new XSSFWorkbook()) {
      workbook.createSheet("Start");
      workbook.createSheet("Ledger");
      workbook.createSheet("End");
      workbook.createSheet("Other").createRow(0).createCell(0).setCellFormula("SUM(Start:End!A1)");
      write(workbook);
    }
    var result =
        assertInstanceOf(
            WorkbookResult.Failure.class,
            run(
                """
                {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
                 "persistence":{"type":"NONE"},
                 "steps":[{"stepId":"edit","target":%s,"action":{"type":"%s"%s}}]}
                """
                    .formatted(
                        structuralTarget(operation),
                        operation,
                        structuralArguments(operation, 0))));
    assertTrue(
        result.problem().message().contains("three-dimensional"), result.problem().message());
  }

  @ParameterizedTest
  @ValueSource(strings = {"\"INDIRECT(\"", "'HYPERLINK('!A1"})
  void preservesQuotedFunctionLikeTextDuringRename(String formula) throws Exception {
    try (var workbook = new XSSFWorkbook()) {
      workbook.createSheet("Ledger");
      workbook.createSheet("HYPERLINK(").createRow(0).createCell(0).setCellValue(4);
      workbook.createSheet("Other").createRow(0).createCell(0).setCellFormula(formula);
      write(workbook);
    }
    assertInstanceOf(WorkbookResult.Success.class, run(renameRequest()));
    try (var workbook = new XSSFWorkbook(root.resolve("changed.xlsx").toFile())) {
      assertEquals(formula, workbook.getSheet("Other").getRow(0).getCell(0).getCellFormula());
    }
  }

  @ParameterizedTest
  @ValueSource(strings = {"INDIRECT(\"Ledger!A1\")", "HYPERLINK(\"#Ledger!A1\")"})
  void refusesRealDynamicFunctionCallsBeforeRename(String formula) throws Exception {
    try (var workbook = new XSSFWorkbook()) {
      workbook.createSheet("Ledger");
      workbook.createSheet("Other").createRow(0).createCell(0).setCellFormula(formula);
      write(workbook);
    }
    var failure = assertInstanceOf(WorkbookResult.Failure.class, run(renameRequest()));
    assertTrue(failure.problem().message().contains("dynamic formula reference"));
    org.junit.jupiter.api.Assertions.assertFalse(Files.exists(root.resolve("changed.xlsx")));
  }

  private static String renameRequest() {
    return """
    {"protocolVersion":2,"source":{"type":"EXISTING","path":"input.xlsx"},
     "persistence":{"type":"SAVE_AS","path":"changed.xlsx","ifExists":"REJECT",
       "security":{"encryption":{"type":"NONE"},"signature":{"type":"NONE"}}},
     "steps":[{"stepId":"rename","target":{"type":"SHEET_BY_NAME","name":"Ledger"},
      "action":{"type":"RENAME_SHEET","newSheetName":"Renamed Data"}}]}
    """;
  }

  private void writeLinkedWorkbook() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      workbook.createSheet("Ledger").createRow(1).createCell(0).setCellValue(4);
      var other = workbook.createSheet("Other");
      var row = other.createRow(0);
      var helper = workbook.getCreationHelper();
      var affected = helper.createHyperlink(org.apache.poi.common.usermodel.HyperlinkType.DOCUMENT);
      affected.setAddress("Ledger!A2");
      row.createCell(0).setHyperlink(affected);
      var preserved =
          helper.createHyperlink(org.apache.poi.common.usermodel.HyperlinkType.DOCUMENT);
      preserved.setAddress("Other!A1");
      row.createCell(1).setHyperlink(preserved);
      row.createCell(2).setCellFormula("Ledger!A2");
      write(workbook);
    }
  }

  private static String structuralTarget(String operation) {
    return "INSERT_ROWS".equals(operation)
        ? """
        {"type":"ROW_BAND_INSERTION","sheetName":"Ledger","beforeRowIndex":0,"rowCount":1}
        """
        : """
        {"type":"SHEET_BY_NAME","name":"Ledger"}
        """;
  }

  private static String structuralArguments(String operation, int moveIndex) {
    return switch (operation) {
      case "RENAME_SHEET", "COPY_SHEET" -> ",\"newSheetName\":\"Changed\"";
      case "MOVE_SHEET" -> ",\"targetIndex\":" + moveIndex;
      default -> "";
    };
  }

  private void write(XSSFWorkbook workbook) throws IOException {
    try (var stream = Files.newOutputStream(root.resolve("input.xlsx"))) {
      workbook.write(stream);
    }
  }

  private WorkbookResult run(String json) throws IOException {
    var request = GridGrindJson.readRequest(json);
    return ExecutionContextFixtureSupport.execute(
        new DefaultGridGrindRequestExecutor(
            NativeInvocationContext.enterOwned(ExecutionConventions.STANDARD)),
        request,
        root);
  }
}
