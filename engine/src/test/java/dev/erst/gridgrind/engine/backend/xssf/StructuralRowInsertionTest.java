package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.vocabulary.ExcelRowSpan;
import dev.erst.gridgrind.engine.layout.StructuralEdits;
import java.io.IOException;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.ValueSource;

/** Checks worksheet-wide insertion and array refusal before any native mutation. */
class StructuralRowInsertionTest {
  @ParameterizedTest
  @CsvSource({"1,2", "2,1"})
  void shiftsReferencesToUnpopulatedRowsWithoutMaterializingThem(int rowIndex, int movedValueRow)
      throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var source = workbook.createSheet("Data");
      source.createRow(0).createCell(0).setCellValue(10);
      source.createRow(1).createCell(0).setCellValue(20);
      var other = workbook.createSheet("Look").createRow(0);
      other.createCell(0).setCellFormula("Data!A10");
      other.createCell(1).setCellFormula("Data!A1");
      var name = workbook.createName();
      name.setNameName("Distant");
      name.setRefersToFormula("Data!$A$10");

      StructuralEdits.insertRows(source, rowIndex, 1);

      assertEquals("Data!A11", other.getCell(0).getCellFormula());
      assertEquals("Data!A1", other.getCell(1).getCellFormula());
      assertEquals("Data!$A$11", name.getRefersToFormula());
      assertEquals(20, source.getRow(movedValueRow).getCell(0).getNumericCellValue());
      assertTrue(source.getLastRowNum() < 3);
    }
  }

  @ParameterizedTest
  @ValueSource(ints = {0, 1, 2})
  void refusesAffectedArrayInsertionAndAllowsAFullGroupShift(int rowIndex) throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Calc");
      sheet.createRow(0).createCell(0).setCellValue("Header");
      sheet.setArrayFormula("B2:B4*C2:C4", CellRangeAddress.valueOf("D2:D4"));

      var failure =
          assertThrows(
              IllegalArgumentException.class, () -> StructuralEdits.insertRows(sheet, rowIndex, 1));

      assertTrue(failure.getMessage().contains("array formula"));
      assertEquals("B2:B4*C2:C4", sheet.getRow(1).getCell(3).getCellFormula());
      assertEquals("D2:D4", sheet.getRow(1).getCell(3).getArrayFormulaRange().formatAsString());

      StructuralEdits.shiftRows(sheet, new ExcelRowSpan(1, 3), 3);

      assertEquals("B5:B7*C5:C7", sheet.getRow(4).getCell(3).getCellFormula());
      assertEquals("D5:D7", sheet.getRow(4).getCell(3).getArrayFormulaRange().formatAsString());
    }
  }
}
