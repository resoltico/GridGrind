package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.plan.CellSelector;
import dev.erst.gridgrind.core.plan.ChartSelector;
import dev.erst.gridgrind.core.plan.ColumnBandSelector;
import dev.erst.gridgrind.core.plan.DrawingObjectSelector;
import dev.erst.gridgrind.core.plan.NamedRangeSelector;
import dev.erst.gridgrind.core.plan.PivotTableSelector;
import dev.erst.gridgrind.core.plan.RangeSelector;
import dev.erst.gridgrind.core.plan.RowBandSelector;
import dev.erst.gridgrind.core.plan.Selector;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.TableSelector;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import java.util.function.UnaryOperator;

/** Binds sheet-qualified selectors to the workbook's stored sheet spelling before execution. */
final class SelectorSheetBinding {
  private SelectorSheetBinding() {}

  static Selector bind(XssfWorkbook workbook, Selector target) {
    UnaryOperator<SheetName> sheet =
        requested ->
            workbook
                .sheets()
                .storedSheetName(requested.value())
                .filter(name -> !name.equals(requested.value()))
                .map(SheetName::new)
                .orElse(requested);
    Selector bound = bind(target, sheet);
    return bound.equals(target) ? target : bound;
  }

  private static Selector bind(Selector target, UnaryOperator<SheetName> sheet) {
    return switch (target) {
      case SheetSelector.ByName s -> new SheetSelector.ByName(sheet.apply(s.name()));
      case SheetSelector.ByNames s ->
          new SheetSelector.ByNames(s.names().stream().map(sheet).distinct().toList());
      case CellSelector.ByAddress s ->
          new CellSelector.ByAddress(sheet.apply(s.sheetName()), s.address());
      case CellSelector.ByAddresses s ->
          new CellSelector.ByAddresses(sheet.apply(s.sheetName()), s.addresses());
      case CellSelector.AllUsedInSheet s ->
          new CellSelector.AllUsedInSheet(sheet.apply(s.sheetName()));
      case RangeSelector.ByRange s ->
          new RangeSelector.ByRange(sheet.apply(s.sheetName()), s.range());
      case RangeSelector.ByRanges s ->
          new RangeSelector.ByRanges(sheet.apply(s.sheetName()), s.ranges());
      case RangeSelector.AllOnSheet s -> new RangeSelector.AllOnSheet(sheet.apply(s.sheetName()));
      case RangeSelector.RectangularWindow s ->
          new RangeSelector.RectangularWindow(
              sheet.apply(s.sheetName()), s.topLeftAddress(), s.rowCount(), s.columnCount());
      case RowBandSelector.Span s ->
          new RowBandSelector.Span(sheet.apply(s.sheetName()), s.firstRowIndex(), s.lastRowIndex());
      case RowBandSelector.Insertion s ->
          new RowBandSelector.Insertion(
              sheet.apply(s.sheetName()), s.beforeRowIndex(), s.rowCount());
      case ColumnBandSelector.Span s ->
          new ColumnBandSelector.Span(
              sheet.apply(s.sheetName()), s.firstColumnIndex(), s.lastColumnIndex());
      case ColumnBandSelector.Insertion s ->
          new ColumnBandSelector.Insertion(
              sheet.apply(s.sheetName()), s.beforeColumnIndex(), s.columnCount());
      case ChartSelector.ByName s ->
          new ChartSelector.ByName(sheet.apply(s.sheetName()), s.chartName());
      case ChartSelector.AllOnSheet s -> new ChartSelector.AllOnSheet(sheet.apply(s.sheetName()));
      case DrawingObjectSelector.ByName s ->
          new DrawingObjectSelector.ByName(sheet.apply(s.sheetName()), s.objectName());
      case DrawingObjectSelector.AllOnSheet s ->
          new DrawingObjectSelector.AllOnSheet(sheet.apply(s.sheetName()));
      case NamedRangeSelector.SheetScope s ->
          new NamedRangeSelector.SheetScope(s.name(), sheet.apply(s.sheetName()));
      case NamedRangeSelector.AnyOf s ->
          new NamedRangeSelector.AnyOf(
              s.selectors().stream()
                  .map(ref -> (NamedRangeSelector.Ref) bind((Selector) ref, sheet))
                  .distinct()
                  .toList());
      case TableSelector.ByNameOnSheet s ->
          new TableSelector.ByNameOnSheet(s.name(), sheet.apply(s.sheetName()));
      case PivotTableSelector.ByNameOnSheet s ->
          new PivotTableSelector.ByNameOnSheet(s.name(), sheet.apply(s.sheetName()));
      default -> target;
    };
  }
}
