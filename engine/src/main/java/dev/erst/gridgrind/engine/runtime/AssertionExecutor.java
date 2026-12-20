package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.plan.AnalysisAssertion;
import dev.erst.gridgrind.core.plan.Assertion;
import dev.erst.gridgrind.core.plan.AssertionFailure;
import dev.erst.gridgrind.core.plan.AssertionResult;
import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.CellAssertion;
import dev.erst.gridgrind.core.plan.CellReadFacet;
import dev.erst.gridgrind.core.plan.CompositeAssertion;
import dev.erst.gridgrind.core.plan.InspectionResult;
import dev.erst.gridgrind.core.plan.PreparedAssertionStep;
import dev.erst.gridgrind.core.plan.PresenceAssertion;
import dev.erst.gridgrind.core.plan.Selector;
import dev.erst.gridgrind.core.plan.WorkbookFactAssertion;
import dev.erst.gridgrind.core.vocabulary.StepId;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookExecutionEngine;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookLocation;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import org.jspecify.annotations.Nullable;

/** Evaluates first-class assertion steps by adapting them onto canonical inspection reads. */
final class AssertionExecutor {
  private final AssertionObservationExecutor observations;
  private final AssertionValueEvaluator valueEvaluator;
  private final AssertionFactEvaluator factEvaluator;
  private final AssertionAnalysisEvaluator analysisEvaluator;

  AssertionExecutor(
      WorkbookExecutionEngine workbookEngine, SemanticSelectorResolver selectorResolver) {
    this.observations = new AssertionObservationExecutor(workbookEngine, selectorResolver);
    this.valueEvaluator = new AssertionValueEvaluator(observations);
    this.factEvaluator = new AssertionFactEvaluator(observations);
    this.analysisEvaluator = new AssertionAnalysisEvaluator(observations);
  }

  AssertionResult execute(
      PreparedAssertionStep prepared, XssfWorkbook workbook, WorkbookLocation workbookLocation)
      throws AssertionFailedException {
    return execute(prepared, workbook, workbookLocation, null);
  }

  AssertionResult execute(
      PreparedAssertionStep prepared,
      XssfWorkbook workbook,
      WorkbookLocation workbookLocation,
      ExecutionJournalRecorder.@Nullable StepHandle journal)
      throws AssertionFailedException {
    return switch (executeCollecting(prepared, workbook, workbookLocation, journal)) {
      case AssertionStepExecution.Passed passed -> passed.result();
      case AssertionStepExecution.Failed failed -> throw failed.failure();
    };
  }

  AssertionStepExecution executeCollecting(
      PreparedAssertionStep prepared, XssfWorkbook workbook, WorkbookLocation workbookLocation) {
    return executeCollecting(prepared, workbook, workbookLocation, null);
  }

  AssertionStepExecution executeCollecting(
      PreparedAssertionStep prepared,
      XssfWorkbook workbook,
      WorkbookLocation workbookLocation,
      ExecutionJournalRecorder.@Nullable StepHandle journal) {
    Objects.requireNonNull(prepared, "prepared must not be null");
    AssertionStep step = prepared.authoredStep();
    Objects.requireNonNull(workbook, "workbook must not be null");
    Objects.requireNonNull(workbookLocation, "workbookLocation must not be null");

    Selector bound = SelectorSheetBinding.bind(workbook, prepared.target());
    AssertionEvaluation evaluation =
        evaluate(step.stepId(), bound, step.assertion(), workbook, workbookLocation);
    if (journal != null) journal.observeAssertion(bound, evaluation.observations());
    if (!evaluation.passed()) {
      AssertionFailure failure =
          new AssertionFailure(
              step.stepId(),
              step.assertion().assertionType(),
              step.target(),
              step.assertion(),
              evaluation.observations());
      AssertionResult result =
          new AssertionResult.Failed(step.stepId(), step.assertion().assertionType(), failure);
      return new AssertionStepExecution.Failed(
          result, new AssertionFailedException(evaluation.message(), failure));
    }
    return new AssertionStepExecution.Passed(
        new AssertionResult.Passed(step.stepId(), step.assertion().assertionType()));
  }

  private AssertionEvaluation evaluate(
      StepId stepId,
      Selector target,
      Assertion assertion,
      XssfWorkbook workbook,
      WorkbookLocation workbookLocation) {
    return switch (assertion) {
      case PresenceAssertion.SheetPresent sheetPresent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, sheetPresent.assertionType(), true, workbook, workbookLocation);
      case PresenceAssertion.SheetAbsent sheetAbsent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, sheetAbsent.assertionType(), false, workbook, workbookLocation);
      case PresenceAssertion.NamedRangePresent namedRangePresent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, namedRangePresent.assertionType(), true, workbook, workbookLocation);
      case PresenceAssertion.NamedRangeAbsent namedRangeAbsent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, namedRangeAbsent.assertionType(), false, workbook, workbookLocation);
      case PresenceAssertion.TablePresent tablePresent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, tablePresent.assertionType(), true, workbook, workbookLocation);
      case PresenceAssertion.TableAbsent tableAbsent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, tableAbsent.assertionType(), false, workbook, workbookLocation);
      case PresenceAssertion.PivotTablePresent pivotTablePresent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, pivotTablePresent.assertionType(), true, workbook, workbookLocation);
      case PresenceAssertion.PivotTableAbsent pivotTableAbsent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, pivotTableAbsent.assertionType(), false, workbook, workbookLocation);
      case PresenceAssertion.ChartPresent chartPresent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, chartPresent.assertionType(), true, workbook, workbookLocation);
      case PresenceAssertion.ChartAbsent chartAbsent ->
          valueEvaluator.evaluateEntityPresence(
              stepId, target, chartAbsent.assertionType(), false, workbook, workbookLocation);
      case CellAssertion.Value cellValue ->
          valueEvaluator.evaluateCellValue(
              stepId,
              target,
              cellValue.expectedValue(),
              workbook,
              workbookLocation,
              CellReadFacet.VALUE);
      case CellAssertion.StoredValue cellValue ->
          valueEvaluator.evaluateCellValue(
              stepId,
              target,
              cellValue.expectedValue(),
              workbook,
              workbookLocation,
              CellReadFacet.STORED_VALUE);
      case CellAssertion.DisplayValue displayValue ->
          valueEvaluator.evaluateDisplayValue(
              stepId, target, displayValue.displayValue(), workbook, workbookLocation);
      case CellAssertion.FormulaText formulaText ->
          valueEvaluator.evaluateFormulaText(
              stepId, target, formulaText.formula(), workbook, workbookLocation);
      case CellAssertion.CellStyle cellStyle ->
          valueEvaluator.evaluateCellStyle(
              stepId, target, cellStyle.style(), workbook, workbookLocation);
      case WorkbookFactAssertion.WorkbookProtectionFacts workbookProtectionFacts ->
          factEvaluator.evaluateWorkbookProtection(
              stepId, target, workbookProtectionFacts.protection(), workbook, workbookLocation);
      case WorkbookFactAssertion.SheetStructureFacts sheetStructureFacts ->
          factEvaluator.evaluateSheetStructure(
              stepId, target, sheetStructureFacts.sheet(), workbook, workbookLocation);
      case WorkbookFactAssertion.NamedRangeFacts namedRangeFacts ->
          factEvaluator.evaluateNamedRangeFacts(
              stepId, target, namedRangeFacts.namedRanges(), workbook, workbookLocation);
      case WorkbookFactAssertion.TableFacts tableFacts ->
          factEvaluator.evaluateTableFacts(
              stepId, target, tableFacts.tables(), workbook, workbookLocation);
      case WorkbookFactAssertion.PivotTableFacts pivotTableFacts ->
          factEvaluator.evaluatePivotFacts(
              stepId, target, pivotTableFacts.pivotTables(), workbook, workbookLocation);
      case WorkbookFactAssertion.ChartFacts chartFacts ->
          factEvaluator.evaluateChartFacts(
              stepId, target, chartFacts.charts(), workbook, workbookLocation);
      case AnalysisAssertion.AnalysisMaxSeverity analysisMaxSeverity ->
          analysisEvaluator.evaluateAnalysisMaxSeverity(
              stepId,
              target,
              analysisMaxSeverity.query(),
              analysisMaxSeverity.maximumSeverity(),
              workbook,
              workbookLocation);
      case AnalysisAssertion.AnalysisFindingPresent analysisFindingPresent ->
          analysisEvaluator.evaluateFindingPresence(
              stepId,
              target,
              analysisFindingPresent.query(),
              analysisFindingPresent.code(),
              analysisFindingPresent.severity(),
              analysisFindingPresent.messageContains(),
              true,
              workbook,
              workbookLocation);
      case AnalysisAssertion.AnalysisFindingAbsent analysisFindingAbsent ->
          analysisEvaluator.evaluateFindingPresence(
              stepId,
              target,
              analysisFindingAbsent.query(),
              analysisFindingAbsent.code(),
              analysisFindingAbsent.severity(),
              analysisFindingAbsent.messageContains(),
              false,
              workbook,
              workbookLocation);
      case CompositeAssertion.AllOf allOf ->
          evaluateAllOf(stepId, target, allOf.assertions(), workbook, workbookLocation);
      case CompositeAssertion.AnyOf anyOf ->
          evaluateAnyOf(stepId, target, anyOf.assertions(), workbook, workbookLocation);
      case CompositeAssertion.Not not ->
          evaluateNot(stepId, target, not.assertion(), workbook, workbookLocation);
    };
  }

  private AssertionEvaluation evaluateAllOf(
      StepId stepId,
      Selector target,
      List<Assertion> assertions,
      XssfWorkbook workbook,
      WorkbookLocation workbookLocation) {
    List<InspectionResult> observations = new ArrayList<>();
    List<String> failures = new ArrayList<>();
    for (Assertion nestedAssertion : assertions) {
      AssertionEvaluation evaluation =
          evaluate(stepId, target, nestedAssertion, workbook, workbookLocation);
      observations.addAll(evaluation.observations());
      if (!evaluation.passed()) {
        failures.add(nestedAssertion.assertionType() + ": " + evaluation.message());
      }
    }
    return failures.isEmpty()
        ? AssertionEvaluation.pass(observations)
        : AssertionEvaluation.fail(
            observations, "ALL_OF failed for " + String.join("; ", failures));
  }

  private AssertionEvaluation evaluateAnyOf(
      StepId stepId,
      Selector target,
      List<Assertion> assertions,
      XssfWorkbook workbook,
      WorkbookLocation workbookLocation) {
    List<InspectionResult> observations = new ArrayList<>();
    List<String> failures = new ArrayList<>();
    for (Assertion nestedAssertion : assertions) {
      AssertionEvaluation evaluation =
          evaluate(stepId, target, nestedAssertion, workbook, workbookLocation);
      observations.addAll(evaluation.observations());
      if (evaluation.passed()) {
        return AssertionEvaluation.pass(observations);
      }
      failures.add(nestedAssertion.assertionType() + ": " + evaluation.message());
    }
    return AssertionEvaluation.fail(
        observations, "ANY_OF failed for " + String.join("; ", failures));
  }

  private AssertionEvaluation evaluateNot(
      StepId stepId,
      Selector target,
      Assertion nestedAssertion,
      XssfWorkbook workbook,
      WorkbookLocation workbookLocation) {
    AssertionEvaluation evaluation =
        evaluate(stepId, target, nestedAssertion, workbook, workbookLocation);
    return evaluation.passed()
        ? AssertionEvaluation.fail(
            evaluation.observations(),
            "NOT failed because nested assertion " + nestedAssertion.assertionType() + " passed")
        : AssertionEvaluation.pass(evaluation.observations());
  }
}
