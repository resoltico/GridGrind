package dev.erst.gridgrind.engine.layout;

import dev.erst.gridgrind.engine.formulas.FormulaReferenceScanner;
import dev.erst.gridgrind.engine.formulas.FormulaReferences;
import dev.erst.gridgrind.engine.poi.SharedFormulaGroups;
import java.util.ArrayList;
import java.util.List;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaShifter;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.jspecify.annotations.Nullable;

/** Expands affected shared formulas before a row transform can change their members differently. */
final class SharedRowFormulaEdits {
  private SharedRowFormulaEdits() {}

  @SuppressWarnings("PMD.CloseResource") // The execution owns the workbook.
  static void materializeAffected(XSSFSheet affected, WorksheetAxisShift shift, String operation) {
    var workbook = affected.getWorkbook();
    var shifter = shift.formulasFor(affected);
    var evaluation = XSSFEvaluationWorkbook.create(workbook);
    var references = new FormulaReferences(workbook);
    var changes = new ArrayList<Expansion>();
    for (var candidate : workbook) {
      planSheet(
          (XSSFSheet) candidate,
          affected,
          shift,
          shifter,
          evaluation,
          references,
          operation,
          changes);
    }
    changes.forEach(Expansion::materialize);
  }

  private static void planSheet(
      XSSFSheet sheet,
      XSSFSheet affected,
      WorksheetAxisShift shift,
      FormulaShifter shifter,
      XSSFEvaluationWorkbook evaluation,
      FormulaReferences references,
      String operation,
      List<Expansion> changes) {
    int scope = sheet.getWorkbook().getSheetIndex(sheet);
    for (var group : new SharedFormulaGroups(sheet, operation).groups()) {
      changes.addAll(
          planGroup(
              group,
              sheet.equals(affected),
              scope,
              shift,
              shifter,
              evaluation,
              references,
              operation));
    }
  }

  private static List<Expansion> planGroup(
      SharedFormulaGroups.Group group,
      boolean onEditedSheet,
      int scope,
      WorksheetAxisShift shift,
      FormulaShifter shifter,
      XSSFEvaluationWorkbook evaluation,
      FormulaReferences references,
      String operation) {
    XSSFCell master = group.master();
    String formula = group.live().getStringValue();
    var inspection = references.inspect(formula, FormulaType.CELL, scope, master.getRowIndex());
    if (!inspection.parsed() || inspection.status() == FormulaReferences.Status.UNASSESSED) {
      throw unsupported(operation, master, null);
    }

    var expansions = new ArrayList<Expansion>(group.cells().size());
    boolean affected = false;
    try {
      for (var cell : group.cells()) {
        String expanded = cell.getCellFormula();
        expansions.add(Expansion.at(cell, expanded));
        affected |=
            (onEditedSheet && movesPosition(shift, cell.getRowIndex()))
                || shifter.adjustFormula(
                    FormulaParser.parse(
                        expanded, evaluation, FormulaType.CELL, scope, cell.getRowIndex()),
                    scope);
      }
    } catch (FormulaParseException | IllegalStateException failure) {
      throw unsupported(operation, master, failure);
    }
    if (!affected) return List.of();
    if (FormulaReferenceScanner.hasStructuredReference(formula)) {
      throw unsupported(operation, master, null);
    }
    return List.copyOf(expansions);
  }

  private static boolean movesPosition(WorksheetAxisShift shift, int row) {
    return (shift.firstMoved() <= row && row <= shift.lastMoved())
        || (shift.firstMoved() + shift.delta() <= row && row <= shift.lastMoved() + shift.delta());
  }

  private static IllegalArgumentException unsupported(
      String operation, XSSFCell cell, @Nullable Throwable cause) {
    return new IllegalArgumentException(
        operation
            + " cannot preserve a shared formula group at "
            + cell.getSheet().getSheetName()
            + "!"
            + cell.getAddress()
            + ".",
        cause);
  }

  private record Expansion(XSSFCell cell, String expression) {
    static Expansion at(XSSFCell cell, String expression) {
      return new Expansion(cell, expression);
    }

    void materialize() {
      // The full group leaves the shared representation. No cell will consult its cached master.
      var formula = cell.getCTCell().getF();
      formula.setStringValue(expression);
      formula.unsetT();
      formula.unsetSi();
      if (formula.isSetRef()) formula.unsetRef();
    }
  }
}
