package dev.erst.gridgrind.engine.layout;

import dev.erst.gridgrind.engine.formulas.FormulaSheetRename;
import dev.erst.gridgrind.engine.poi.WorksheetFormulaRewrites;
import java.util.ArrayList;
import java.util.List;
import java.util.function.Consumer;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.xmlbeans.XmlObject;

/** Plans sheet-qualified reference rewrites before changing the workbook's stored sheet name. */
public final class SheetRename {
  private static final String WORKSHEET_FORMULAS =
      "declare namespace s='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; "
          + ".//s:formula | .//s:formula1 | .//s:formula2";
  private static final String TABLE_FORMULAS =
      "declare namespace s='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; "
          + ".//s:calculatedColumnFormula | .//s:totalsRowFormula";

  private SheetRename() {}

  /** Applies a verified sheet rename and its modeled reference edits. */
  public static void apply(XSSFWorkbook workbook, int index, String newName) {
    StructuralRelationships.requireKnownImpact(workbook.getSheetAt(index), "RENAME_SHEET");
    new StructuralFormulaImpact(workbook, "RENAME_SHEET", false, null).check(workbook, null);
    String oldName = workbook.getSheetName(index);
    var edits = new ArrayList<Runnable>();
    for (var candidate : workbook) {
      var sheet = (XSSFSheet) candidate;
      planSheet(workbook, sheet, oldName, newName, "RENAME_SHEET", edits);
      edits.addAll(StructuralHyperlinks.planRename(sheet, oldName, newName));
    }
    for (var name : workbook.getAllNames()) {
      plan(
          workbook,
          name.getSheetIndex(),
          name.getRefersToFormula(),
          FormulaType.NAMEDRANGE,
          oldName,
          newName,
          name::setRefersToFormula,
          edits);
    }
    edits.forEach(Runnable::run);
    workbook.getCTWorkbook().getSheets().getSheetArray(index).setName(newName);
  }

  /** Refuses deletion when a surviving part depends on the deleted sheet. */
  @SuppressWarnings("PMD.CloseResource") // The execution owns the sheet's workbook.
  public static void requireDeletable(XSSFSheet affected) {
    var workbook = affected.getWorkbook();
    new StructuralFormulaImpact(workbook, "DELETE_SHEET", true, affected).check(workbook, affected);
    int index = workbook.getSheetIndex(affected);
    String oldName = affected.getSheetName();
    // Only the presence of a rewrite is used. No replacement is ever applied on deletion.
    String probe = "Deleted Sheet".equals(oldName) ? "Removed Sheet" : "Deleted Sheet";
    var edits = new ArrayList<Runnable>();
    for (var candidate : workbook) {
      var sheet = (XSSFSheet) candidate;
      if (sheet.equals(affected)) continue;
      StructuralHyperlinks.requireUnaffected(sheet, affected, "DELETE_SHEET");
      for (var pivot : sheet.getPivotTables()) {
        var cache = pivot.getPivotCacheDefinition().getCTPivotCacheDefinition().getCacheSource();
        var source = cache == null ? null : cache.getWorksheetSource();
        if (source == null || source.isSetName() || source.getSheet() == null) {
          throw new IllegalArgumentException(
              "DELETE_SHEET cannot establish the surviving pivot source.");
        }
      }
      planSheet(workbook, sheet, oldName, probe, "DELETE_SHEET", edits);
      requireNoRewrites(edits, oldName, sheet.getSheetName());
    }
    for (var name : workbook.getAllNames()) {
      if (name.getSheetIndex() == index) continue;
      plan(
          workbook,
          name.getSheetIndex(),
          name.getRefersToFormula(),
          FormulaType.NAMEDRANGE,
          oldName,
          probe,
          _ -> {},
          edits);
      requireNoRewrites(edits, oldName, name.getNameName());
    }
  }

  private static void requireNoRewrites(List<Runnable> edits, String sheet, String owner) {
    if (!edits.isEmpty()) {
      throw new IllegalArgumentException(
          "DELETE_SHEET cannot remove "
              + sheet
              + " because "
              + owner
              + " contains a surviving reference to it.");
    }
  }

  /** Refuses reordering or copying when formulas depend on sheet order or dynamic targets. */
  public static void requireStableSheetOrder(XSSFWorkbook workbook, String operation) {
    new StructuralFormulaImpact(workbook, operation, true, null).check(workbook, null);
  }

  /** Refuses coordinate edits when foreign worksheet metadata needs a reference transform. */
  @SuppressWarnings("PMD.CloseResource") // The execution owns the sheet's workbook.
  static void requirePreservedMetadata(XSSFSheet owner, XSSFSheet affected, String operation) {
    StructuralHyperlinks.requireUnaffected(owner, affected, operation);
    var edits = new ArrayList<Runnable>();
    var workbook = owner.getWorkbook();
    int scope = workbook.getSheetIndex(owner);
    String name = affected.getSheetName();
    String probe = "Edited Sheet".equals(name) ? "Changed Sheet" : "Edited Sheet";
    if (!owner.equals(affected)) {
      planXml(workbook, scope, owner.getCTWorksheet(), WORKSHEET_FORMULAS, name, probe, edits);
    }
    for (var table : owner.getTables()) {
      planXml(workbook, scope, table.getCTTable(), TABLE_FORMULAS, name, probe, edits);
    }
    if (!edits.isEmpty()) {
      throw new IllegalArgumentException(
          operation
              + " cannot preserve metadata formulas on "
              + owner.getSheetName()
              + " referencing "
              + name
              + ".");
    }
  }

  private static void planSheet(
      XSSFWorkbook workbook,
      XSSFSheet sheet,
      String oldName,
      String newName,
      String operation,
      List<Runnable> edits) {
    int scope = workbook.getSheetIndex(sheet);
    edits.addAll(
        WorksheetFormulaRewrites.plan(
            sheet,
            operation,
            (cell, text) ->
                renameReference(workbook, scope, text, FormulaType.CELL, oldName, newName)));
    var drawing = sheet.getDrawingPatriarch();
    if (drawing != null) {
      for (var chart : drawing.getCharts()) {
        planXml(
            workbook,
            scope,
            chart.getCTChartSpace(),
            "declare namespace c='http://schemas.openxmlformats.org/drawingml/2006/chart'; .//c:f",
            oldName,
            newName,
            edits);
      }
    }
    planXml(workbook, scope, sheet.getCTWorksheet(), WORKSHEET_FORMULAS, oldName, newName, edits);
    for (var table : sheet.getTables()) {
      planXml(workbook, scope, table.getCTTable(), TABLE_FORMULAS, oldName, newName, edits);
    }
    for (var pivot : sheet.getPivotTables()) {
      var source = pivot.getPivotCacheDefinition().getCTPivotCacheDefinition().getCacheSource();
      if (source != null && source.isSetWorksheetSource()) {
        var worksheetSource = source.getWorksheetSource();
        if (oldName.equalsIgnoreCase(worksheetSource.getSheet())) {
          edits.add(() -> worksheetSource.setSheet(newName));
        }
      }
    }
  }

  private static void planXml(
      XSSFWorkbook workbook,
      int scope,
      XmlObject part,
      String selector,
      String oldName,
      String newName,
      List<Runnable> edits) {
    for (var node : part.selectPath(selector)) {
      try (var cursor = node.newCursor()) {
        plan(
            workbook,
            scope,
            cursor.getTextValue(),
            FormulaType.CELL,
            oldName,
            newName,
            updated -> {
              try (var edit = node.newCursor()) {
                edit.setTextValue(updated);
              }
            },
            edits);
      }
    }
  }

  private static void plan(
      XSSFWorkbook workbook,
      int scope,
      @org.jspecify.annotations.Nullable String text,
      FormulaType type,
      String oldName,
      String newName,
      Consumer<String> setter,
      List<Runnable> edits) {
    if (text == null) return;
    String updated = renameReference(workbook, scope, text, type, oldName, newName);
    if (!text.equals(updated)) edits.add(() -> setter.accept(updated));
  }

  private static String renameReference(
      XSSFWorkbook workbook,
      int scope,
      String text,
      FormulaType type,
      String oldName,
      String newName) {
    if (!text.contains("!")) return text;
    if (!text.toLowerCase(java.util.Locale.ROOT)
        .contains(oldName.replace("'", "''").toLowerCase(java.util.Locale.ROOT))) return text;
    return FormulaSheetRename.renameSheet(workbook, text, type, scope, oldName, newName);
  }
}
