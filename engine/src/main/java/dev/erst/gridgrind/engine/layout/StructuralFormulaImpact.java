package dev.erst.gridgrind.engine.layout;

import dev.erst.gridgrind.engine.formulas.FormulaReferences;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.xmlbeans.XmlObject;
import org.jspecify.annotations.Nullable;

/** Accounts for references whose meaning depends on sheet order or runtime-computed text. */
final class StructuralFormulaImpact {
  private static final String SHEET_METADATA =
      "declare namespace s='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; "
          + ".//s:formula | .//s:formula1 | .//s:formula2";
  private static final String TABLE_FORMULAS =
      "declare namespace s='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; "
          + ".//s:calculatedColumnFormula | .//s:totalsRowFormula";
  private static final String CHART_FORMULAS =
      "declare namespace c='http://schemas.openxmlformats.org/drawingml/2006/chart'; .//c:f";

  private final FormulaReferences references;
  private final String operation;
  private final boolean changesOrder;
  private final java.util.Set<String> deletedTables;

  StructuralFormulaImpact(
      XSSFWorkbook workbook, String operation, boolean changesOrder, @Nullable XSSFSheet deleted) {
    this.references = new FormulaReferences(workbook);
    this.operation = operation;
    this.changesOrder = changesOrder;
    this.deletedTables =
        deleted == null
            ? java.util.Set.of()
            : deleted.getTables().stream()
                .map(table ->
                    dev.erst.gridgrind.engine.formulas.FormulaReferenceScanner.referenceKey(
                        table.getName()))
                .collect(java.util.stream.Collectors.toUnmodifiableSet());
  }

  void check(XSSFWorkbook backing, @Nullable XSSFSheet removed) {
    for (var candidate : backing) {
      var sheet = (XSSFSheet) candidate;
      if (sheet.equals(removed)) continue;
      int scope = backing.getSheetIndex(sheet);
      for (var row : sheet) {
        for (var cell : row) {
          var xml = ((XSSFCell) cell).getCTCell();
          if (xml.isSetF()) check(xml.getF().getStringValue(), FormulaType.CELL, scope);
        }
      }
      check(sheet.getCTWorksheet(), SHEET_METADATA, scope);
      for (var table : sheet.getTables()) check(table.getCTTable(), TABLE_FORMULAS, scope);
      var drawing = sheet.getDrawingPatriarch();
      if (drawing != null) {
        for (var chart : drawing.getCharts()) check(chart.getCTChartSpace(), CHART_FORMULAS, scope);
      }
    }
    int removedIndex = removed == null ? -2 : backing.getSheetIndex(removed);
    for (var name : backing.getAllNames()) {
      if (name.getSheetIndex() != removedIndex) {
        check(name.getRefersToFormula(), FormulaType.NAMEDRANGE, name.getSheetIndex());
      }
    }
  }

  private void check(XmlObject part, String selector, int scope) {
    for (var formula : part.selectPath(selector)) {
      try (var cursor = formula.newCursor()) {
        check(cursor.getTextValue(), FormulaType.CELL, scope);
      }
    }
  }

  private void check(@Nullable String formula, FormulaType type, int scope) {
    if (formula == null || formula.isBlank()) return;
    switch (dev.erst.gridgrind.engine.formulas.FormulaReferenceScanner.firstHazard(
        formula, deletedTables, true)) {
      case TABLE ->
          throw new IllegalArgumentException(operation + " would remove a referenced table.");
      case DYNAMIC ->
          throw new IllegalArgumentException(
              operation + " cannot establish a dynamic formula reference.");
      case NAME, REFERENCE_ERROR, NONE -> {}
    }
    int colon = formula.indexOf(':');
    if (!changesOrder || colon < 0 || colon >= formula.lastIndexOf('!')) return;
    if (references.spansLocalSheets(formula, type, scope)) {
      throw new IllegalArgumentException(
          operation + " cannot preserve a three-dimensional sheet range.");
    }
  }
}
