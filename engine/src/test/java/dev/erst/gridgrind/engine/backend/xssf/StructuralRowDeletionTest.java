package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.vocabulary.ExcelRowSpan;
import dev.erst.gridgrind.engine.layout.StructuralEdits;
import java.io.IOException;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

/** Checks worksheet-wide references without materializing the empty worksheet tail. */
class StructuralRowDeletionTest {
  @Test
  void shiftsReferencesWithoutCreatingPhysicalRowsForTheEmptyTail() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var source = workbook.createSheet("Data");
      source.createRow(0).createCell(0).setCellValue(10);
      source.createRow(1).createCell(0).setCellValue(20);
      var formula = workbook.createSheet("Look").createRow(0).createCell(0);
      formula.setCellFormula("Data!A1048576");
      var name = workbook.createName();
      name.setNameName("FarValue");
      name.setRefersToFormula("Data!$A$1000000");

      StructuralEdits.deleteRows(source, new ExcelRowSpan(1, 1));

      assertEquals(1, source.getPhysicalNumberOfRows());
      assertEquals("Data!A1048575", formula.getCellFormula());
      assertEquals("Data!$A$999999", name.getRefersToFormula());
    }
  }

  @Test
  void refusesADeletionThatWouldTruncateAnArrayGroup() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      sheet.setArrayFormula("1+1", CellRangeAddress.valueOf("B1:B2"));

      var failure =
          assertThrows(
              IllegalArgumentException.class,
              () -> StructuralEdits.deleteRows(sheet, new ExcelRowSpan(1, 1)));

      assertTrue(failure.getMessage().contains("array formula"));
      assertTrue(sheet.getRow(1).getCell(1).isPartOfArrayFormulaGroup());
    }
  }
}
