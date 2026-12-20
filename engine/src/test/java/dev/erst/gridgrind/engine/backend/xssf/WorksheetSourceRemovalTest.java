package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.formula.NamedRangeScopeReport;
import dev.erst.gridgrind.core.vocabulary.AnalysisFindingCode;
import dev.erst.gridgrind.core.vocabulary.SheetLabel;
import dev.erst.gridgrind.engine.validation.DataValidationAdapter;
import java.io.IOException;
import java.util.List;
import java.util.function.Consumer;
import java.util.stream.Stream;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STDataValidationOperator;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STDataValidationType;

/** Checks live scoped worksheet dependencies and validation's read-only classifications. */
class WorksheetSourceRemovalTest {
  @Test
  void protectsCellFormulaSource() throws IOException {
    assertProtectsScopedSource(
        sheet -> sheet.createRow(0).createCell(0).setCellFormula("Threshold+1"));
  }

  @Test
  void protectsValidationFormulaSource() throws IOException {
    assertProtectsScopedSource(sheet -> addValidation(sheet, "Threshold"));
  }

  @Test
  void protectsConditionalFormattingFormulaSource() throws IOException {
    assertProtectsScopedSource(sheet -> {
      var block = sheet.getCTWorksheet().addNewConditionalFormatting();
      block.setSqref(List.of("B2"));
      block.addNewCfRule().addFormula("Threshold>1");
    });
  }

  @SuppressWarnings("PMD.CloseResource") // XssfWorkbook owns and closes the native workbook.
  private static void assertProtectsScopedSource(Consumer<XSSFSheet> consumer) throws IOException {
    try (var workbook = XssfWorkbooks.create()) {
      var nativeWorkbook = workbook.xssfWorkbook();
      var sheet = nativeWorkbook.createSheet("Data");
      var global = nativeWorkbook.createName();
      global.setNameName("Threshold");
      global.setRefersToFormula("Data!$A$2");
      var local = nativeWorkbook.createName();
      local.setSheetIndex(0);
      local.setNameName("Threshold");
      local.setRefersToFormula("Data!$A$3");
      consumer.accept(sheet);

      assertEquals(
          "Threshold",
          workbook.names().deleteNamedRange("Threshold", new NamedRangeScopeReport.Workbook()));
      var refusal =
          assertThrows(
              IllegalArgumentException.class,
              () ->
                  workbook
                      .names()
                      .deleteNamedRange(
                          "Threshold", new NamedRangeScopeReport.Sheet(new SheetLabel("Data"))));
      assertTrue(refusal.getMessage().contains("depends on it"), refusal::getMessage);
      assertEquals(List.of(local), nativeWorkbook.getAllNames());
    }
  }

  @ParameterizedTest
  @MethodSource("validationFindings")
  void validationHealthDistinguishesLiteralsBrokenReferencesAndUnsupportedFunctions(
      String formula, List<AnalysisFindingCode> expected) throws IOException {
    try (var workbook = XssfWorkbooks.create()) {
      var sheet = workbook.xssfWorkbook().createSheet("Data");
      addValidation(sheet, formula);
      var findings = new DataValidationAdapter().dataValidationHealthFindings("Data", sheet);
      assertEquals(expected, findings.stream().map(finding -> finding.code()).toList());
      assertEquals(
          formula,
          sheet.getCTWorksheet().getDataValidations().getDataValidationArray(0).getFormula1());
      assertTrue(workbook.xssfWorkbook().getAllNames().isEmpty());
    }
  }

  @Test
  void validationHealthDistinguishesARepeatedBindingFromACycle() throws IOException {
    try (var workbook = XssfWorkbooks.create()) {
      var sheet = workbook.xssfWorkbook().createSheet("Data");
      var shared = sheet.getWorkbook().createName();
      shared.setNameName("SharedName");
      shared.setRefersToFormula("Data!$A$1");
      var left = sheet.getWorkbook().createName();
      left.setNameName("LeftName");
      left.setRefersToFormula("SharedName");
      var right = sheet.getWorkbook().createName();
      right.setNameName("RightName");
      right.setRefersToFormula("SharedName");
      addValidation(sheet, "SUM(LeftName,RightName)");

      var adapter = new DataValidationAdapter();
      assertTrue(adapter.dataValidationHealthFindings("Data", sheet).isEmpty());
      shared.setRefersToFormula("RightName");
      assertEquals(
          List.of(AnalysisFindingCode.DATA_VALIDATION_BROKEN_FORMULA),
          adapter.dataValidationHealthFindings("Data", sheet).stream()
              .map(finding -> finding.code())
              .toList());
    }
  }

  private static Stream<Arguments> validationFindings() {
    var broken = List.of(AnalysisFindingCode.DATA_VALIDATION_BROKEN_FORMULA);
    return Stream.of(
        Arguments.of("LEN(\"#REF!\")", List.of()),
        Arguments.of("Threshold", broken),
        Arguments.of("Data!#REF!", broken),
        Arguments.of(
            "'[other.xlsx]Sheet1'!$A$1",
            List.of(AnalysisFindingCode.DATA_VALIDATION_UNSUPPORTED_RULE)),
        Arguments.of(
            "_xlfn.FILTER(A1:A2,A1:A2>0)",
            List.of(AnalysisFindingCode.DATA_VALIDATION_UNSUPPORTED_RULE)));
  }

  private static void addValidation(XSSFSheet sheet, String formula) {
    var rule = sheet.getCTWorksheet().addNewDataValidations().addNewDataValidation();
    rule.setType(STDataValidationType.WHOLE);
    rule.setOperator(STDataValidationOperator.GREATER_THAN);
    rule.setSqref(List.of("B2"));
    rule.setFormula1(formula);
  }
}
