package dev.erst.gridgrind.engine.backend.eventread;

import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

import dev.erst.gridgrind.core.model.formula.FormulaEnvironmentSpec;
import dev.erst.gridgrind.core.model.value.CellRowSpec;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.ExecutionModeSpec;
import dev.erst.gridgrind.core.plan.ExecutionPolicySpec;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.function.UnaryOperator;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/**
 * Exercises the bounded verifier with independently authored packages, including negative controls.
 */
class AppendArtifactVerifierTest {
  @TempDir Path scratch;

  @Test
  void refusesAStagedRowWithAMissingCell() throws IOException {
    assertDoesNotThrow(() ->
        AppendArtifactVerifier.verify(written("complete.xlsx", List.of(4.0, 7.0)), request()));
    assertThrows(
        IOException.class,
        () -> AppendArtifactVerifier.verify(written("missing.xlsx", List.of(4.0)), request()));
  }

  @Test
  void refusesABrokenWorksheetRelationship() throws IOException {
    Path original = written("source.xlsx", List.of(4.0, 7.0));
    Path broken = scratch.resolve("broken.xlsx");
    withoutWorksheetPart(original, broken);
    assertThrows(IOException.class, () -> AppendArtifactVerifier.verify(broken, request()));
  }

  @Test
  void refusesRowsOutsideSheetDataEvenWhenTheyContainEveryExpectedValue() throws Exception {
    Path source = written("source.xlsx", List.of(4.0, 7.0));
    Path moved = scratch.resolve("moved.xlsx");
    rewrite(
        source,
        moved,
        "xl/worksheets/sheet1.xml",
        xml ->
            xml.replace("<sheetData>", "<sheetData/><extLst><ext uri=\"urn:test\">")
                .replace("</sheetData>", "</ext></extLst>"));
    try (var normal = new XSSFWorkbook(source.toFile());
        var changed = new XSSFWorkbook(moved.toFile())) {
      assertEquals(1, normal.getSheetAt(0).getPhysicalNumberOfRows());
      assertEquals(0, changed.getSheetAt(0).getPhysicalNumberOfRows());
    }
    assertThrows(IOException.class, () -> AppendArtifactVerifier.verify(moved, request()));
  }

  @Test
  void refusesACellWithOnlyAFormulaAndAnEmptyValue() throws Exception {
    Path source = written("source.xlsx", List.of(4.0, 7.0));
    Path changed = scratch.resolve("changed.xlsx");
    rewrite(
        source,
        changed,
        "xl/worksheets/sheet1.xml",
        xml -> xml.replace("<v>4.0</v>", "<f>4</f><v/>"));
    try (var workbook = new XSSFWorkbook(changed.toFile())) {
      assertEquals("4", workbook.getSheetAt(0).getRow(0).getCell(0).getCellFormula());
    }
    assertThrows(IOException.class, () -> AppendArtifactVerifier.verify(changed, request()));
  }

  @Test
  void refusesAWorksheetRelationshipPointingAtWorkbookStyles() throws IOException {
    Path source = written("source.xlsx", List.of(4.0, 7.0));
    Path wrong = scratch.resolve("wrong-target.xlsx");
    rewrite(
        source,
        wrong,
        "xl/_rels/workbook.xml.rels",
        xml -> xml.replace("worksheets/sheet1.xml", "styles.xml"));
    assertThrows(IOException.class, () -> AppendArtifactVerifier.verify(wrong, request()));
  }

  private static void withoutWorksheetPart(Path original, Path broken) throws IOException {
    rewrite(original, broken, "xl/worksheets/sheet1.xml", null);
  }

  @SuppressWarnings(
      "PMD.AvoidInstantiatingObjectsInLoops") // Zip entries belong to the output archive.
  private static void rewrite(
      Path original,
      Path changed,
      String part,
      @org.jspecify.annotations.Nullable UnaryOperator<String> change)
      throws IOException {
    try (ZipFile source = new ZipFile(original.toFile());
        ZipOutputStream output = new ZipOutputStream(Files.newOutputStream(changed))) {
      var entries = source.entries();
      while (entries.hasMoreElements()) {
        ZipEntry entry = entries.nextElement();
        boolean selected = part.equals(entry.getName());
        if (selected && change == null) continue;
        output.putNextEntry(new ZipEntry(entry.getName()));
        try (var input = source.getInputStream(entry)) {
          if (selected && change != null) {
            output.write(
                change
                    .apply(new String(input.readAllBytes(), StandardCharsets.UTF_8))
                    .getBytes(StandardCharsets.UTF_8));
          } else {
            input.transferTo(output);
          }
        }
        output.closeEntry();
      }
    }
  }

  @org.junit.jupiter.params.ParameterizedTest
  @org.junit.jupiter.params.provider.CsvSource({"Ledger,ledger", "Café,Cafe\u0301"})
  void verifiesAliasesAgainstTheCanonicalStreamingSheet(String stored, String requested)
      throws Exception {
    var canonical = new SheetSelector.ByName(new SheetName(stored));
    var alias = new SheetSelector.ByName(new SheetName(requested));
    Path artifact = scratch.resolve("aliased.xlsx");
    try (var writer =
        new dev.erst.gridgrind.engine.backend.streaming.StreamingWorkbookWriter(false)) {
      writer.apply(
          new dev.erst.gridgrind.core.plan.ResolvedStep(
              canonical, new WorkbookMutationAction.EnsureSheet()));
      var resolved =
          writer.apply(
              new dev.erst.gridgrind.core.plan.ResolvedStep(
                  alias,
                  new dev.erst.gridgrind.core.plan.ResolvedMutationAction.AppendRow(
                      List.of(
                          new dev.erst.gridgrind.core.model.value.CellValueSpec.NumberValue(4.0),
                          new dev.erst.gridgrind.core.model.value.CellValueSpec.NumberValue(
                              7.0)))));
      assertEquals(canonical, resolved);
      writer.save(
          artifact,
          dev.erst.gridgrind.engine.backend.xssf.WorkbookArtifactWriteDisposition.CREATE_NEW);
    }
    AppendArtifactVerifier.verify(artifact, request(canonical, alias));
    try (var workbook = new XSSFWorkbook(artifact.toFile())) {
      assertEquals(1, workbook.getNumberOfSheets());
      assertEquals(stored, workbook.getSheetName(0));
      assertEquals(7.0, workbook.getSheetAt(0).getRow(0).getCell(1).getNumericCellValue());
    }
  }

  private static WorkbookPlan request() {
    var sheet = new SheetSelector.ByName(new SheetName("Data"));
    return request(sheet, sheet);
  }

  private static WorkbookPlan request(SheetSelector.ByName sheet, SheetSelector.ByName appendTo) {
    return WorkbookPlan.standard(
        new WorkbookPlan.WorkbookSource.New(),
        new WorkbookPlan.WorkbookPersistence.SaveAs(
            "out.xlsx", WorkbookPlan.WorkbookPersistence.IfExists.REJECT),
        ExecutionPolicySpec.mode(new ExecutionModeSpec.StreamingWrite()),
        FormulaEnvironmentSpec.empty(),
        List.of(
            new MutationStep(new StepId("sheet"), sheet, new WorkbookMutationAction.EnsureSheet()),
            new MutationStep(
                new StepId("data"),
                appendTo,
                new CellMutationAction.AppendRow(
                    new CellRowSpec.NumberValues(List.of(4.0, 7.0))))));
  }

  private Path written(String name, List<Double> values) throws IOException {
    Path target = scratch.resolve(name);
    try (var workbook = new SXSSFWorkbook();
        var output = Files.newOutputStream(target)) {
      var row = workbook.createSheet("Data").createRow(0);
      for (int index = 0; index < values.size(); index++) {
        row.createCell(index).setCellValue(values.get(index));
      }
      workbook.write(output);
    }
    return target;
  }
}
