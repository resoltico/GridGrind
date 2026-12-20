package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.vocabulary.ExcelColumnSpan;
import dev.erst.gridgrind.engine.layout.StructuralEdits;
import java.io.IOException;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

/** Checks the separation between sparse cells and workbook-wide column coordinates. */
class StructuralColumnCoordinatesTest {
  @Test
  void shiftsAnUnpopulatedNameAndDrawingAfterTheLastPhysicalCell() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      var cell = sheet.createRow(0).createCell(2);
      cell.setCellValue(3);
      var name = workbook.createName();
      name.setNameName("Distant");
      name.setRefersToFormula("Data!$J$1");
      var drawing = sheet.createDrawingPatriarch();
      drawing.createSimpleShape(drawing.createAnchor(0, 0, 0, 0, 9, 1, 11, 3));

      StructuralEdits.insertColumns(sheet, 3, 1);

      assertEquals("Data!$K$1", name.getRefersToFormula());
      assertEquals(10, drawing.getCTDrawing().getTwoCellAnchorArray(0).getFrom().getCol());
      assertEquals(1, sheet.getRow(0).getPhysicalNumberOfCells());

      StructuralEdits.deleteColumns(sheet, new ExcelColumnSpan(2, 2));

      assertEquals("Data!$J$1", name.getRefersToFormula());
      assertEquals(9, drawing.getCTDrawing().getTwoCellAnchorArray(0).getFrom().getCol());
      assertEquals(0, sheet.getRow(0).getPhysicalNumberOfCells());
    }
  }

  @Test
  void stillRefusesColumnEditsWhenTheWorkbookHasCellFormulas() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      sheet.createRow(0).createCell(0).setCellFormula("1+1");
      var failure =
          assertThrows(
              IllegalArgumentException.class, () -> StructuralEdits.insertColumns(sheet, 0, 1));
      assertTrue(failure.getMessage().contains("formulas"));
      assertEquals("1+1", sheet.getRow(0).getCell(0).getCellFormula());
    }
  }
}
