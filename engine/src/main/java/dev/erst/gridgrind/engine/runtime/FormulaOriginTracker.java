package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.model.formula.ResolvedFormula;
import dev.erst.gridgrind.core.model.value.ResolvedCellWrite;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.CellSelector;
import dev.erst.gridgrind.core.plan.RangeSelector;
import dev.erst.gridgrind.core.plan.ResolvedMutationAction;
import dev.erst.gridgrind.core.plan.ResolvedStep;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.StepReference;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.RangeRef;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import java.util.Collections;
import java.util.HashMap;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import java.util.stream.IntStream;

/** Tracks request-authored normal-formula cells without evaluating opaque formula content. */
@SuppressWarnings(
    "PMD.UseConcurrentHashMap") // One tracker belongs to one sequential request execution.
final class FormulaOriginTracker {
  private final Map<CellKey, StepReference> origins = new HashMap<>();

  FormulaWrites plannedWrites(XssfWorkbook workbook, ResolvedStep step) {
    Objects.requireNonNull(workbook, "workbook must not be null");
    Objects.requireNonNull(step, "step must not be null");
    return switch (step.action()) {
      case ResolvedMutationAction.SetCell setCell ->
          formulaFor(setCell.value())
              .map(formula ->
                  new FormulaWrites(
                      Map.of(
                          new CellCoordinate(
                              ((CellSelector.ByAddress) step.target()).sheetName().value(),
                              ((CellSelector.ByAddress) step.target()).address()),
                          formula)))
              .orElseGet(FormulaWrites::none);
      case ResolvedMutationAction.SetRange setRange -> rangeWrites(step, setRange);
      case ResolvedMutationAction.SetArrayFormula setArrayFormula ->
          arrayFormulaWrites(step, setArrayFormula);
      case CellMutationAction.ClearRange _, CellMutationAction.ClearArrayFormula _ ->
          FormulaWrites.none();
      case ResolvedMutationAction.AppendRow appendRow -> appendWrites(workbook, step, appendRow);
      default -> FormulaWrites.none();
    };
  }

  void record(XssfWorkbook workbook, FormulaWrites writes, StepReference authoringStep) {
    Objects.requireNonNull(workbook, "workbook must not be null");
    Objects.requireNonNull(writes, "writes must not be null");
    Objects.requireNonNull(authoringStep, "authoringStep must not be null");
    pruneStaleOrigins(workbook);
    for (Map.Entry<CellCoordinate, String> entry : writes.cells().entrySet()) {
      recordFormula(entry.getKey(), entry.getValue(), authoringStep);
    }
  }

  Optional<StepReference> originFor(Throwable failure) {
    if (!(failure instanceof Exception exception)) {
      return Optional.empty();
    }
    return ExecutionExceptionDiagnosticFields.sheetNameFor(exception)
        .flatMap(sheetName ->
            ExecutionExceptionDiagnosticFields.addressFor(exception)
                .flatMap(address -> originFor(sheetName, address)));
  }

  Optional<StepReference> originFor(String sheetName, String address) {
    Objects.requireNonNull(sheetName, "sheetName must not be null");
    Objects.requireNonNull(address, "address must not be null");
    return origins.entrySet().stream()
        .filter(entry ->
            entry.getKey().sheetName().equals(sheetName)
                && entry.getKey().address().value().equals(address))
        .map(Map.Entry::getValue)
        .findFirst();
  }

  private FormulaWrites rangeWrites(ResolvedStep step, ResolvedMutationAction.SetRange setRange) {
    RangeRef range = ((RangeSelector.ByRange) step.target()).range();
    Map<CellCoordinate, String> writes = new HashMap<>();
    for (int rowOffset = 0; rowOffset < setRange.rows().size(); rowOffset++) {
      for (int columnOffset = 0;
          columnOffset < setRange.rows().get(rowOffset).size();
          columnOffset++) {
        if (setRange.rows().get(rowOffset).get(columnOffset) instanceof ResolvedFormula formula) {
          writes.put(
              coordinate(
                  ((RangeSelector.ByRange) step.target()).sheetName().value(),
                  range.firstRow() + rowOffset,
                  range.firstColumn() + columnOffset),
              formula.value());
        }
      }
    }
    return new FormulaWrites(writes);
  }

  private FormulaWrites arrayFormulaWrites(
      ResolvedStep step, ResolvedMutationAction.SetArrayFormula setArrayFormula) {
    RangeRef range = ((RangeSelector.ByRange) step.target()).range();
    Map<CellCoordinate, String> writes = new HashMap<>();
    IntStream.rangeClosed(range.firstRow(), range.lastRow())
        .forEach(row ->
            IntStream.rangeClosed(range.firstColumn(), range.lastColumn())
                .forEach(column ->
                    writes.put(
                        coordinate(
                            ((RangeSelector.ByRange) step.target()).sheetName().value(),
                            row,
                            column),
                        setArrayFormula.formula().formula())));
    return new FormulaWrites(writes);
  }

  private FormulaWrites appendWrites(
      XssfWorkbook workbook, ResolvedStep step, ResolvedMutationAction.AppendRow appendRow) {
    int rowIndex =
        workbook
            .sheet(((SheetSelector.ByName) step.target()).name().value())
            .cells()
            .nextAppendRowIndex();
    Map<CellCoordinate, String> writes = new HashMap<>();
    for (int column = 0; column < appendRow.values().size(); column++) {
      if (appendRow.values().get(column) instanceof ResolvedFormula formula) {
        writes.put(
            coordinate(((SheetSelector.ByName) step.target()).name().value(), rowIndex, column),
            formula.value());
      }
    }
    return new FormulaWrites(writes);
  }

  private static Optional<String> formulaFor(ResolvedCellWrite value) {
    if (value instanceof ResolvedFormula formula) {
      return Optional.of(formula.value());
    }
    return Optional.empty();
  }

  private void recordFormula(
      CellCoordinate coordinate, String formula, StepReference authoringStep) {
    origins.put(new CellKey(coordinate.sheetName(), coordinate.address(), formula), authoringStep);
  }

  private static CellCoordinate coordinate(String sheetName, int rowIndex, int columnIndex) {
    return new CellCoordinate(sheetName, new CellAddress(rowIndex, columnIndex));
  }

  private void pruneStaleOrigins(XssfWorkbook workbook) {
    origins
        .keySet()
        .removeIf(key ->
            !workbook
                .formulas()
                .matchesStoredFormula(key.sheetName(), key.address(), key.formula()));
  }

  record FormulaWrites(Map<CellCoordinate, String> cells) {
    FormulaWrites {
      Objects.requireNonNull(cells, "cells must not be null");
      cells = Collections.unmodifiableMap(cells);
    }

    static FormulaWrites none() {
      return new FormulaWrites(Map.of());
    }
  }

  record CellCoordinate(String sheetName, CellAddress address) {
    CellCoordinate {
      Objects.requireNonNull(sheetName, "sheetName must not be null");
      Objects.requireNonNull(address, "address must not be null");
    }
  }

  private record CellKey(String sheetName, CellAddress address, String formula) {
    private CellKey {
      Objects.requireNonNull(sheetName, "sheetName must not be null");
      Objects.requireNonNull(address, "address must not be null");
      Objects.requireNonNull(formula, "formula must not be null");
    }
  }
}
