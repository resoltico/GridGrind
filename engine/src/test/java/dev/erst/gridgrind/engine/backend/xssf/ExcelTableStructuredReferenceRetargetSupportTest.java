package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

import dev.erst.gridgrind.engine.formulas.CopiedFormulaReferences;
import java.io.IOException;
import java.util.List;
import java.util.Map;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

/** Checks structured-reference binding in expressions on a copied sheet. */
class ExcelTableStructuredReferenceRetargetSupportTest {
  @Test
  void retargetsStructuredAndLocalCoordinatesWhileKeepingTextAndExternalOperands()
      throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      workbook.createSheet("Source");
      var copy = workbook.createSheet("Source Copy");
      copy.createRow(0).createCell(0).setCellValue("Amount");
      copy.createRow(1).createCell(0).setCellValue(10);
      var table = copy.createTable(new AreaReference("A1:A2", SpreadsheetVersion.EXCEL2007));
      table.setName("Transactions_Copy2");
      table.setDisplayName("Transactions_Copy2");
      var bindings =
          new CopiedFormulaReferences(
              workbook,
              "Source",
              "Source Copy",
              List.of("Transactions", "Other"),
              Map.of("Transactions", "Transactions_Copy2"));
      assertEquals(
          "SUM(Transactions_Copy2[Amount])+'Source Copy'!B2+SUM(Other[Amount])+LEN(\"Transactions[Amount]\")+'[other.xlsx]Source'!A1",
          bindings.rebind(
              "SUM(transactions[Amount])+Source!B2+SUM(Other[Amount])+LEN(\"Transactions[Amount]\")+'[other.xlsx]Source'!A1",
              0));
      assertThrows(
          IllegalArgumentException.class, () -> bindings.rebind("SUM(Transactions[Missing])", 0));
    }
  }

  @Test
  void refusesAmbiguousAffectedStoredTableSpelling() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      workbook.createSheet("Source");
      workbook.createSheet("Copy");
      var bindings =
          new CopiedFormulaReferences(
              workbook,
              "Source",
              "Copy",
              List.of("Transactions", "Transactıons"),
              Map.of("Transactions", "Transactions_Copy2"));
      assertThrows(
          IllegalArgumentException.class, () -> bindings.rebind("SUM(TRANSACTIONS[Amount])", 0));
    }
  }
}
