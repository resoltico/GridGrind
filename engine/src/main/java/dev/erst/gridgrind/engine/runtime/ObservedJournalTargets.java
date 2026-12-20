package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.model.formula.NamedRangeScopeReport;
import dev.erst.gridgrind.core.plan.InspectionResult;
import dev.erst.gridgrind.core.plan.Selector;
import dev.erst.gridgrind.core.plan.SheetInspectionResult;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.TableCellSelector;
import dev.erst.gridgrind.core.plan.WorkbookAssetInspectionResult;
import dev.erst.gridgrind.core.plan.WorkbookInspectionResult;
import dev.erst.gridgrind.core.result.ExecutionJournal;
import java.util.List;
import java.util.Optional;

/**
 * Projects identities from the operation's own observations without querying the workbook again.
 */
final class ObservedJournalTargets {
  private ObservedJournalTargets() {}

  static Optional<List<ExecutionJournal.Target>> from(Selector selector, InspectionResult result) {
    return switch (result) {
      case WorkbookInspectionResult.SheetsResult sheets ->
          Optional.of(sheets.sheetNames().stream().map(name -> sheet(name.value())).toList());
      case SheetInspectionResult.SheetSummaryResult summary
          when selector instanceof SheetSelector ->
          Optional.of(List.of(sheet(summary.sheet().sheetName().value())));
      case WorkbookAssetInspectionResult.TablesResult tables ->
          Optional.of(
              tables.tables().stream()
                  .map(table ->
                      new ExecutionJournal.Target(
                          "TABLE", "Table " + table.sheetName() + "!" + table.name()))
                  .toList());
      case WorkbookAssetInspectionResult.PivotTablesResult pivots ->
          Optional.of(
              pivots.pivotTables().stream()
                  .map(pivot ->
                      new ExecutionJournal.Target(
                          "PIVOT_TABLE", "Pivot table " + pivot.sheetName() + "!" + pivot.name()))
                  .toList());
      case WorkbookInspectionResult.NamedRangesResult names ->
          Optional.of(
              names.namedRanges().stream()
                  .map(name ->
                      new ExecutionJournal.Target(
                          "NAMED_RANGE",
                          switch (name.scope()) {
                            case NamedRangeScopeReport.Workbook _ ->
                                "Workbook-scoped named range " + name.name();
                            case NamedRangeScopeReport.Sheet scoped ->
                                "Sheet-scoped named range "
                                    + scoped.sheetName()
                                    + "!"
                                    + name.name();
                          }))
                  .toList());
      case WorkbookAssetInspectionResult.ChartsResult charts ->
          Optional.of(
              charts.charts().stream()
                  .map(chart ->
                      new ExecutionJournal.Target(
                          "CHART", "Chart " + charts.sheetName() + "!" + chart.name()))
                  .toList());
      case WorkbookAssetInspectionResult.DrawingObjectsResult drawings ->
          Optional.of(
              drawings.drawingObjects().stream()
                  .map(drawing ->
                      new ExecutionJournal.Target(
                          "DRAWING",
                          "Drawing object " + drawings.sheetName() + "!" + drawing.name()))
                  .toList());
      case SheetInspectionResult.CellsResult cells when selector instanceof TableCellSelector ->
          Optional.of(
              cells.cells().stream()
                  .map(cell ->
                      new ExecutionJournal.Target(
                          "CELL", "Cell " + cells.sheetName() + "!" + cell.address()))
                  .toList());
      default -> Optional.empty();
    };
  }

  private static ExecutionJournal.Target sheet(String name) {
    return new ExecutionJournal.Target("SHEET", "Sheet " + name);
  }
}
