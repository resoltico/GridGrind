package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.plan.ChartSelector;
import dev.erst.gridgrind.core.plan.InspectionQuery;
import dev.erst.gridgrind.core.plan.InspectionResult;
import dev.erst.gridgrind.core.plan.NamedRangeSelector;
import dev.erst.gridgrind.core.plan.PivotTableSelector;
import dev.erst.gridgrind.core.plan.Selector;
import dev.erst.gridgrind.core.plan.SelectorTypes;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.TableSelector;
import dev.erst.gridgrind.core.plan.WorkbookAssetInspectionResult;
import dev.erst.gridgrind.core.plan.WorkbookAssetIntrospectionQuery;
import dev.erst.gridgrind.core.plan.WorkbookInspectionResult;
import dev.erst.gridgrind.core.plan.WorkbookIntrospectionQuery;
import dev.erst.gridgrind.core.vocabulary.SheetLabel;
import dev.erst.gridgrind.core.vocabulary.StepId;
import dev.erst.gridgrind.engine.backend.xssf.NamedRangeNotFoundException;
import dev.erst.gridgrind.engine.backend.xssf.SheetNotFoundException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookExecutionEngine;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookLocation;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import java.util.List;
import java.util.Objects;

/** Shared assertion observation adapter over selector resolution and workbook read execution. */
final class AssertionObservationExecutor {
  private final WorkbookExecutionEngine workbookEngine;
  private final SemanticSelectorResolver selectorResolver;

  AssertionObservationExecutor(
      WorkbookExecutionEngine workbookEngine, SemanticSelectorResolver selectorResolver) {
    this.workbookEngine = Objects.requireNonNull(workbookEngine, "workbookEngine must not be null");
    this.selectorResolver =
        Objects.requireNonNull(selectorResolver, "selectorResolver must not be null");
  }

  InspectionResult executeObservation(
      StepId stepId,
      Selector target,
      InspectionQuery query,
      XssfWorkbook workbook,
      WorkbookLocation workbookLocation) {
    SemanticSelectorResolver.ResolvedInspectionTarget resolvedTarget =
        selectorResolver.resolveInspectionTarget(stepId, workbook, target, query);
    if (resolvedTarget.isShortCircuit()) {
      return Objects.requireNonNull(
          resolvedTarget.shortCircuitResult(), "short-circuit observation result must be present");
    }
    InspectionResult result =
        workbookEngine
            .read(
                workbook,
                workbookLocation,
                resolvedInspection(
                    stepId,
                    Objects.requireNonNull(
                        resolvedTarget.selector(), "resolved selector must be present"),
                    query))
            .getFirst();
    return result;
  }

  InspectionResult presenceObservation(
      StepId stepId, Selector target, XssfWorkbook workbook, WorkbookLocation workbookLocation) {
    try {
      return switch (target) {
        case SheetSelector.All _ ->
            new WorkbookInspectionResult.SheetsResult(
                stepId, workbook.sheets().sheetNames().stream().map(SheetLabel::new).toList());
        case SheetSelector.ByName byName ->
            new WorkbookInspectionResult.SheetsResult(
                stepId,
                workbook
                    .sheets()
                    .storedSheetName(byName.name().value())
                    .map(SheetLabel::new)
                    .stream()
                    .toList());
        case SheetSelector.ByNames byNames ->
            new WorkbookInspectionResult.SheetsResult(
                stepId,
                byNames.names().stream()
                    .map(dev.erst.gridgrind.core.vocabulary.WireString::value)
                    .map(workbook.sheets()::storedSheetName)
                    .flatMap(java.util.Optional::stream)
                    .map(SheetLabel::new)
                    .toList());
        case NamedRangeSelector selector ->
            executeObservation(
                stepId,
                selector,
                new WorkbookIntrospectionQuery.GetNamedRanges(),
                workbook,
                workbookLocation);
        case TableSelector selector ->
            executeObservation(
                stepId,
                selector,
                new WorkbookAssetIntrospectionQuery.GetTables(),
                workbook,
                workbookLocation);
        case PivotTableSelector selector ->
            executeObservation(
                stepId,
                selector,
                new WorkbookAssetIntrospectionQuery.GetPivotTables(),
                workbook,
                workbookLocation);
        case ChartSelector selector ->
            executeObservation(
                stepId,
                selector,
                new WorkbookAssetIntrospectionQuery.GetCharts(),
                workbook,
                workbookLocation);
        default ->
            throw new IllegalArgumentException(
                "Unsupported presence assertion target: "
                    + SelectorTypes.typeIdsFor(target.getClass()).getFirst());
      };
    } catch (NamedRangeNotFoundException | SheetNotFoundException ignored) {
      return zeroMatchPresenceObservation(stepId, target);
    }
  }

  static InspectionResult zeroMatchPresenceObservation(StepId stepId, Selector target) {
    return switch (target) {
      case NamedRangeSelector _ ->
          new WorkbookInspectionResult.NamedRangesResult(stepId, List.of());
      case TableSelector _ -> new WorkbookAssetInspectionResult.TablesResult(stepId, List.of());
      case PivotTableSelector _ ->
          new WorkbookAssetInspectionResult.PivotTablesResult(stepId, List.of());
      case ChartSelector.AllOnSheet selector ->
          new WorkbookAssetInspectionResult.ChartsResult(
              stepId, new SheetLabel(selector.sheetName().value()), List.of());
      case ChartSelector.ByName selector ->
          new WorkbookAssetInspectionResult.ChartsResult(
              stepId, new SheetLabel(selector.sheetName().value()), List.of());
      default ->
          throw new IllegalArgumentException(
              "Unsupported presence assertion target: "
                  + SelectorTypes.displayName(target.getClass()));
    };
  }

  static int observedCount(InspectionResult observation) {
    return switch (observation) {
      case WorkbookInspectionResult.SheetsResult result -> result.sheetNames().size();
      case WorkbookInspectionResult.NamedRangesResult result -> result.namedRanges().size();
      case WorkbookAssetInspectionResult.TablesResult result -> result.tables().size();
      case WorkbookAssetInspectionResult.PivotTablesResult result -> result.pivotTables().size();
      case WorkbookAssetInspectionResult.ChartsResult result -> result.charts().size();
      default ->
          throw new IllegalArgumentException(
              "Unsupported presence observation result: " + observation.getClass().getSimpleName());
    };
  }

  private static dev.erst.gridgrind.core.plan.ResolvedInspectionStep resolvedInspection(
      dev.erst.gridgrind.core.vocabulary.StepId id,
      dev.erst.gridgrind.core.plan.Selector target,
      dev.erst.gridgrind.core.plan.InspectionQuery query) {
    return new dev.erst.gridgrind.core.plan.ResolvedInspectionStep(
        id, (dev.erst.gridgrind.core.plan.ResolvedTarget) target, query);
  }
}
