package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.vocabulary.ExcelColumnSpan;
import dev.erst.gridgrind.engine.layout.StructuralEdits;
import java.io.IOException;
import java.util.Map;
import java.util.stream.Collectors;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

/** Checks the physical links and merges left by column edits. */
class StructuralAnchorImpactTest {
  @Test
  void overlappingColumnShiftDisplacesOnlyTheDestinationLink() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      var row = sheet.createRow(0);
      for (int i = 0; i < 4; i++) {
        var cell = row.createCell(i);
        cell.setCellValue(i + 1);
        var link = workbook.getCreationHelper().createHyperlink(HyperlinkType.URL);
        link.setAddress("https://example.com/" + (i + 1));
        cell.setHyperlink(link);
      }

      StructuralEdits.shiftColumns(sheet, new ExcelColumnSpan(0, 1), 1);

      assertEquals(
          Map.of(
              "B1",
              "https://example.com/1",
              "C1",
              "https://example.com/2",
              "D1",
              "https://example.com/4"),
          sheet.getHyperlinkList().stream()
              .collect(Collectors.toMap(link -> link.getCellRef(), link -> link.getAddress())));
      assertEquals(1, row.getCell(1).getNumericCellValue());
      assertEquals(2, row.getCell(2).getNumericCellValue());
      assertEquals(4, row.getCell(3).getNumericCellValue());
    }
  }

  @Test
  void partialMergeRefusalPreservesCellsAndAllowsAnInsertionBeforeTheMerge() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      sheet.createRow(0).createCell(0).setCellValue("Heading");
      sheet.createRow(2).createCell(2).setCellValue(33);
      sheet.addMergedRegion(CellRangeAddress.valueOf("A1:B3"));

      var failure =
          assertThrows(
              IllegalArgumentException.class, () -> StructuralEdits.insertColumns(sheet, 1, 1));

      assertTrue(failure.getMessage().contains("merged range A1:B3"));
      assertEquals("A1:B3", sheet.getMergedRegion(0).formatAsString());
      assertEquals(33, sheet.getRow(2).getCell(2).getNumericCellValue());

      StructuralEdits.insertColumns(sheet, 0, 1);

      assertEquals("B1:C3", sheet.getMergedRegion(0).formatAsString());
      assertEquals("Heading", sheet.getRow(0).getCell(1).getStringCellValue());
      assertEquals(33, sheet.getRow(2).getCell(3).getNumericCellValue());
    }
  }
}
