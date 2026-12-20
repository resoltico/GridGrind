package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.vocabulary.ExcelColumnSpan;
import dev.erst.gridgrind.core.vocabulary.ExcelRowSpan;
import dev.erst.gridgrind.engine.layout.StructuralEdits;
import java.io.IOException;
import java.util.List;
import java.util.function.Consumer;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.MethodSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STDataValidationType;

/** Checks edited references independently of the stationary validation's coverage. */
class ValidationCoordinateImpactTest {
  @ParameterizedTest
  @MethodSource("destructiveEdits")
  void refusesAnAffectedThresholdAndPreservesAnUnaffectedOne(Consumer<XSSFSheet> edit)
      throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      sheet.createRow(0).createCell(0).setCellValue(7);
      sheet.createRow(1).createCell(1).setCellValue(4);
      sheet.createRow(2).createCell(2).setCellValue(8);
      var validations = sheet.getCTWorksheet().addNewDataValidations();
      var validation = validations.addNewDataValidation();
      validation.setType(STDataValidationType.WHOLE);
      validation.setSqref(List.of("A1"));
      validation.setFormula1("$B$2");
      var failure = assertThrows(IllegalArgumentException.class, () -> edit.accept(sheet));
      assertTrue(failure.getMessage().contains("data-validation formula"));
      assertEquals(4, sheet.getRow(1).getCell(1).getNumericCellValue());
      assertEquals("$B$2", validation.getFormula1());

      validation.setFormula1("$A$1");
      edit.accept(sheet);
      assertEquals("$A$1", validation.getFormula1());
      assertEquals(List.of("A1"), validation.getSqref());
      assertEquals(7, sheet.getRow(0).getCell(0).getNumericCellValue());
    }
  }

  @org.junit.jupiter.api.Test
  void refusesAReferenceToTheLastRowWhenDeletingMultipleTerminalRows() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      int last = org.apache.poi.ss.SpreadsheetVersion.EXCEL2007.getLastRowIndex();
      sheet.createRow(last).createCell(0).setCellValue(4);
      var validation = sheet.getCTWorksheet().addNewDataValidations().addNewDataValidation();
      validation.setType(STDataValidationType.WHOLE);
      validation.setSqref(List.of("B1"));
      validation.setFormula1("$A$1048576");

      var failure =
          assertThrows(
              IllegalArgumentException.class,
              () -> StructuralEdits.deleteRows(sheet, new ExcelRowSpan(last - 1, last)));

      assertTrue(failure.getMessage().contains("data-validation formula"));
      assertEquals(4, sheet.getRow(last).getCell(0).getNumericCellValue());
    }
  }

  private static List<Consumer<XSSFSheet>> destructiveEdits() {
    return List.of(
        sheet -> StructuralEdits.deleteRows(sheet, new ExcelRowSpan(1, 1)),
        sheet -> StructuralEdits.shiftRows(sheet, new ExcelRowSpan(1, 1), 1),
        sheet -> StructuralEdits.deleteColumns(sheet, new ExcelColumnSpan(1, 1)),
        sheet -> StructuralEdits.shiftColumns(sheet, new ExcelColumnSpan(1, 1), 1));
  }
}
