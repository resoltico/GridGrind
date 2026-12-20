package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.vocabulary.SheetCopyPosition;
import dev.erst.gridgrind.engine.cells.StoredFormulaCache;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.function.Consumer;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellFormulaType;

/** Checks live POI expansion of the master and follower immediately after structural rewrites. */
class SharedFormulaStructuralRewriteTest {
  @TempDir Path temp;

  @Test
  void copyRebindsOnlyTheClonedSharedGroup() throws IOException {
    assertLiveRebinding(
        workbook ->
            workbook.sheets().copySheet("Data", "Data Copy", new SheetCopyPosition.AppendAtEnd()),
        "Data Copy");
  }

  @Test
  void renameRebindsTheLiveSharedGroup() throws IOException {
    assertLiveRebinding(
        workbook -> workbook.sheets().renameSheet("Data", "Renamed Data"), "Renamed Data");
  }

  private void assertLiveRebinding(Consumer<XssfWorkbook> operation, String targetName)
      throws IOException {
    Path fixture = temp.resolve("shared.xlsx");
    seedSharedGroup(fixture);
    try (var workbook =
        XssfWorkbooks.open(fixture, ExcelTempFileFactoryTestSupport.tempFileFactory())) {
      var source = workbook.xssfWorkbook().getSheet("Data");
      assertEquals("Data!A2*2", source.getRow(1).getCell(1).getCellFormula());
      operation.accept(workbook);
      var target = workbook.xssfWorkbook().getSheet(targetName);
      var master = target.getRow(0).getCell(1);
      var follower = target.getRow(1).getCell(1);
      assertEquals("'" + targetName + "'!A1*2", master.getCellFormula());
      assertEquals("'" + targetName + "'!A2*2", follower.getCellFormula());
      assertEquals(master.getCellFormula(), master.getCTCell().getF().getStringValue());
      assertEquals(STCellFormulaType.SHARED, follower.getCTCell().getF().getT());
      assertTrue(StoredFormulaCache.read(master).isEmpty());
      assertTrue(StoredFormulaCache.read(follower).isEmpty());
    }
  }

  private static void seedSharedGroup(Path path) throws IOException {
    try (var workbook = new XSSFWorkbook();
        var output = Files.newOutputStream(path)) {
      var sheet = workbook.createSheet("Data");
      var first = sheet.createRow(0);
      var second = sheet.createRow(1);
      first.createCell(0).setCellValue(10);
      second.createCell(0).setCellValue(200);
      var master = seedMember(first.createCell(1), "Data!A1*2", "20");
      master.getCTCell().getF().setRef("B1:B2");
      seedMember(second.createCell(1), "", "400");
      workbook.write(output);
    }
  }

  private static XSSFCell seedMember(XSSFCell cell, String expression, String cache) {
    var formula = cell.getCTCell().addNewF();
    formula.setT(STCellFormulaType.SHARED);
    formula.setSi(0);
    formula.setStringValue(expression);
    cell.getCTCell().setV(cache);
    return cell;
  }
}
