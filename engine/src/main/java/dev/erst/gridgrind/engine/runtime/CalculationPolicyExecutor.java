package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.model.formula.CalculationExecutionStatus;
import dev.erst.gridgrind.core.model.formula.CalculationPolicySpec;
import dev.erst.gridgrind.core.model.formula.CalculationReport;
import dev.erst.gridgrind.core.model.formula.CalculationStrategySpec;
import dev.erst.gridgrind.core.model.formula.FormulaCapabilityKind;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.vocabulary.TextValidation;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import dev.erst.gridgrind.engine.formulas.ArrayFormulaStructureException;
import dev.erst.gridgrind.engine.formulas.FormulaAdapter.TargetPreflight;
import java.util.Comparator;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** Applies the explicit calculation policy against a fully opened workbook. */
final class CalculationPolicyExecutor {
  private CalculationPolicyExecutor() {}

  static CalculationPolicySpec normalize(CalculationPolicySpec policy) {
    return policy == null ? CalculationPolicySpec.defaults() : policy;
  }

  static boolean allowsEventRead(CalculationPolicySpec policy) {
    return normalize(policy).allowsEventRead();
  }

  static boolean allowsStreamingWrite(CalculationPolicySpec policy) {
    return normalize(policy).allowsStreamingWrite();
  }

  static boolean requiresMutationPrefix(CalculationPolicySpec policy) {
    return normalize(policy).requiresMutationPrefix();
  }

  static CalculationReport notRequestedReport(CalculationPolicySpec policy) {
    CalculationPolicySpec effective = normalize(policy);
    return new CalculationReport(
        effective,
        new CalculationReport.Execution(CalculationExecutionStatus.NOT_REQUESTED, 0, false, false));
  }

  static PreflightOutcome preflight(XssfWorkbook workbook, CalculationPolicySpec policy) {
    Objects.requireNonNull(workbook, "workbook must not be null");
    CalculationPolicySpec effective = normalize(policy);
    return switch (effective.effectiveStrategy()) {
      case CalculationStrategySpec.DoNotCalculate _ -> PreflightOutcome.empty();
      case CalculationStrategySpec.DeferredCalculation _ -> preflightLenientAll(workbook);
      case CalculationStrategySpec.ClearCachesOnly _ -> PreflightOutcome.empty();
      case CalculationStrategySpec.EvaluateAll _ -> preflightAll(workbook);
      case CalculationStrategySpec.EvaluateTargets evaluateTargets ->
          preflightTargets(workbook, evaluateTargets);
    };
  }

  static ExecutionOutcome execute(
      XssfWorkbook workbook,
      CalculationPolicySpec policy,
      PreflightOutcome preflight,
      boolean edited) {
    Objects.requireNonNull(workbook, "workbook must not be null");
    CalculationPolicySpec effective = normalize(policy);
    boolean invalidated =
        edited
            && !(effective.effectiveStrategy() instanceof CalculationStrategySpec.EvaluateAll)
            && !(effective.effectiveStrategy() instanceof CalculationStrategySpec.ClearCachesOnly)
            && workbook.formulas().containsFormula();
    if (invalidated) workbook.formulas().clearCaches();
    return switch (effective.effectiveStrategy()) {
      case CalculationStrategySpec.DoNotCalculate _,
          CalculationStrategySpec.DeferredCalculation _ ->
          executeDeferred(workbook, effective, invalidated);
      case CalculationStrategySpec.ClearCachesOnly _ -> executeClearCachesOnly(workbook, effective);
      case CalculationStrategySpec.EvaluateTargets _ ->
          executeEvaluateTargets(
              workbook, effective, preflight.preparedTargets().orElseThrow(), invalidated);
      case CalculationStrategySpec.EvaluateAll _ ->
          executeEvaluateAll(workbook, effective, preflight.evaluationTargetCount());
    };
  }

  static CalculationReport report(
      CalculationPolicySpec policy,
      Optional<CalculationReport.Preflight> preflight,
      CalculationReport.Execution execution) {
    return new CalculationReport(normalize(policy), preflight, execution);
  }

  private static PreflightOutcome preflightAll(XssfWorkbook workbook) {
    try {
      return buildPreflightOutcome(
          CalculationReport.Scope.WORKBOOK,
          workbook.formulas().assessAllCapabilities(),
          Optional.empty());
    } catch (ArrayFormulaStructureException failure) {
      List<CalculationReport.FormulaCapability> assessments =
          failure.formula().isBlank()
              ? List.of()
              : List.of(
                  new CalculationReport.FormulaCapability(
                      new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                          new dev.erst.gridgrind.core.vocabulary.SheetName(failure.sheetName()),
                          new dev.erst.gridgrind.core.vocabulary.CellAddress(failure.address())),
                      failure.formula(),
                      FormulaCapabilityKind.UNEVALUABLE_NOW,
                      Optional.of(GridGrindProblemCode.UNSUPPORTED_FORMULA),
                      Optional.of(GridGrindProblems.messageFor(failure))));
      var outcome =
          buildPreflightOutcome(CalculationReport.Scope.WORKBOOK, assessments, Optional.empty());
      return new PreflightOutcome(
          outcome.report(),
          outcome.evaluationTargetCount(),
          outcome.preparedTargets(),
          Optional.of(arrayFailure(failure)));
    }
  }

  private static PreflightOutcome preflightLenientAll(XssfWorkbook workbook) {
    return withoutBlockingFailure(preflightAll(workbook));
  }

  private static PreflightOutcome preflightTargets(
      XssfWorkbook workbook, CalculationStrategySpec.EvaluateTargets strategy) {
    TargetPreflight prepared = workbook.formulas().prepareTargets(strategy.cells());
    return buildPreflightOutcome(
        CalculationReport.Scope.TARGETS, prepared.formulas(), Optional.of(prepared));
  }

  private static PreflightOutcome withoutBlockingFailure(PreflightOutcome outcome) {
    return new PreflightOutcome(
        outcome.report(),
        outcome.evaluationTargetCount(),
        outcome.preparedTargets(),
        Optional.empty());
  }

  private static PreflightOutcome buildPreflightOutcome(
      CalculationReport.Scope scope,
      List<CalculationReport.FormulaCapability> assessments,
      Optional<TargetPreflight> prepared) {
    Optional<List<CalculationReport.TargetFailure>> failures =
        prepared.map(TargetPreflight::failures).filter(items -> !items.isEmpty());
    CalculationReport.Preflight report =
        new CalculationReport.Preflight(
            scope,
            assessments.size(),
            CalculationCapabilities.summaryFor(assessments),
            assessments,
            failures);
    if (failures.isPresent()) {
      var failure = failures.orElseThrow().getFirst();
      var array = prepared.map(TargetPreflight::arrayFailure).orElse(null);
      if (array != null && failure.problemCode() == GridGrindProblemCode.UNSUPPORTED_FORMULA) {
        return new PreflightOutcome(
            Optional.of(report), assessments.size(), prepared, Optional.of(arrayFailure(array)));
      }
      return new PreflightOutcome(
          Optional.of(report),
          assessments.size(),
          prepared,
          Optional.of(
              new FailureDetail(
                  failure.problemCode(),
                  Phase.PREFLIGHT,
                  failure.cell().sheetName().value(),
                  failure.cell().address().value(),
                  null,
                  failure.message(),
                  null)));
    }
    Optional<CalculationReport.FormulaCapability> blocking =
        mostSevereBlockingAssessment(assessments);
    return new PreflightOutcome(
        Optional.of(report),
        assessments.size(),
        prepared,
        blocking.map(assessment ->
            new FailureDetail(
                assessment.problemCode().orElse(null),
                Phase.PREFLIGHT,
                assessment.cell().sheetName().value(),
                assessment.cell().address().value(),
                assessment.formula(),
                assessment
                    .message()
                    .orElse(
                        "Calculation preflight found formulas that are not immediately evaluable."),
                null)));
  }

  private static ExecutionOutcome executeDeferred(
      XssfWorkbook workbook, CalculationPolicySpec policy, boolean invalidated) {
    boolean marked = policy.markRecalculateOnOpen();
    if (marked) workbook.formulas().markRecalculateOnOpen();
    CalculationExecutionStatus status =
        invalidated
                || marked
                || policy.effectiveStrategy() instanceof CalculationStrategySpec.DeferredCalculation
            ? CalculationExecutionStatus.DEFERRED
            : CalculationExecutionStatus.NOT_REQUESTED;
    return new ExecutionOutcome(
        new CalculationReport.Execution(status, 0, invalidated, marked), Optional.empty());
  }

  private static ExecutionOutcome executeClearCachesOnly(
      XssfWorkbook workbook, CalculationPolicySpec policy) {
    try {
      workbook.formulas().clearCaches();
      boolean marked = false;
      if (policy.markRecalculateOnOpen()) {
        workbook.formulas().markRecalculateOnOpen();
        marked = true;
      }
      return new ExecutionOutcome(
          new CalculationReport.Execution(CalculationExecutionStatus.SUCCEEDED, 0, true, marked),
          Optional.empty());
    } catch (RuntimeException exception) {
      return new ExecutionOutcome(
          new CalculationReport.Execution(
              CalculationExecutionStatus.FAILED,
              0,
              false,
              false,
              Optional.of(GridGrindProblems.messageFor(exception))),
          Optional.of(new FailureDetail(Phase.EXECUTION, exception)));
    }
  }

  private static ExecutionOutcome executeEvaluateAll(
      XssfWorkbook workbook, CalculationPolicySpec policy, int evaluationTargetCount) {
    try {
      workbook.formulas().evaluateAll();
      boolean marked = false;
      if (policy.markRecalculateOnOpen()) {
        workbook.formulas().markRecalculateOnOpen();
        marked = true;
      }
      return new ExecutionOutcome(
          new CalculationReport.Execution(
              CalculationExecutionStatus.SUCCEEDED, evaluationTargetCount, false, marked),
          Optional.empty());
    } catch (RuntimeException exception) {
      return new ExecutionOutcome(
          new CalculationReport.Execution(
              CalculationExecutionStatus.FAILED,
              0,
              false,
              false,
              Optional.of(GridGrindProblems.messageFor(exception))),
          Optional.of(new FailureDetail(Phase.EXECUTION, exception)));
    }
  }

  private static ExecutionOutcome executeEvaluateTargets(
      XssfWorkbook workbook,
      CalculationPolicySpec policy,
      TargetPreflight prepared,
      boolean invalidated) {
    try {
      workbook.formulas().evaluatePrepared(prepared);
      boolean marked = false;
      if (policy.markRecalculateOnOpen()) {
        workbook.formulas().markRecalculateOnOpen();
        marked = true;
      }
      return new ExecutionOutcome(
          new CalculationReport.Execution(
              CalculationExecutionStatus.SUCCEEDED, prepared.cells().size(), invalidated, marked),
          Optional.empty());
    } catch (RuntimeException exception) {
      return new ExecutionOutcome(
          new CalculationReport.Execution(
              CalculationExecutionStatus.FAILED,
              0,
              false,
              false,
              Optional.of(GridGrindProblems.messageFor(exception))),
          Optional.of(new FailureDetail(Phase.EXECUTION, exception)));
    }
  }

  private static Optional<CalculationReport.FormulaCapability> mostSevereBlockingAssessment(
      List<CalculationReport.FormulaCapability> assessments) {
    return assessments.stream()
        .filter(assessment -> assessment.capability() != FormulaCapabilityKind.EVALUABLE_NOW)
        .min(Comparator.comparingInt(CalculationCapabilities::severityRank));
  }

  private static FailureDetail arrayFailure(ArrayFormulaStructureException failure) {
    return new FailureDetail(
        GridGrindProblemCode.UNSUPPORTED_FORMULA,
        Phase.PREFLIGHT,
        failure.sheetName(),
        failure.address(),
        failure.formula().isBlank() ? null : failure.formula(),
        GridGrindProblems.messageFor(failure),
        failure);
  }

  record PreflightOutcome(
      Optional<CalculationReport.Preflight> report,
      int evaluationTargetCount,
      Optional<TargetPreflight> preparedTargets,
      Optional<FailureDetail> failure) {
    static PreflightOutcome empty() {
      return new PreflightOutcome(Optional.empty(), 0, Optional.empty(), Optional.empty());
    }

    PreflightOutcome {
      Objects.requireNonNull(preparedTargets, "preparedTargets must not be null");
      report = Objects.requireNonNullElseGet(report, Optional::empty);
      failure = Objects.requireNonNullElseGet(failure, Optional::empty);
      if (evaluationTargetCount < 0) {
        throw new IllegalArgumentException("evaluationTargetCount must be >= 0");
      }
    }
  }

  record ExecutionOutcome(CalculationReport.Execution report, Optional<FailureDetail> failure) {
    ExecutionOutcome {
      Objects.requireNonNull(report, "report must not be null");
      failure = Objects.requireNonNullElseGet(failure, Optional::empty);
    }
  }

  /** Distinguishes failures raised during preflight from failures raised during execution. */
  enum Phase {
    /** Failure raised while classifying formula capability before evaluation begins. */
    PREFLIGHT,
    /** Failure raised while executing the requested calculation strategy. */
    EXECUTION
  }

  record FailureDetail(
      @Nullable GridGrindProblemCode code,
      Phase phase,
      @Nullable String sheetName,
      @Nullable String address,
      @Nullable String formula,
      String message,
      @Nullable RuntimeException exception) {
    FailureDetail {
      Objects.requireNonNull(phase, "phase must not be null");
      TextValidation.requireNonBlank(message, "message");
      if (code == null && exception == null) {
        throw new IllegalArgumentException("code or exception must be present");
      }
    }

    FailureDetail(Phase phase, RuntimeException exception) {
      this(null, phase, null, null, null, GridGrindProblems.messageFor(exception), exception);
    }
  }
}
