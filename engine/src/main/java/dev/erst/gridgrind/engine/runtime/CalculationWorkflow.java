package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.model.formula.CalculationExecutionStatus;
import dev.erst.gridgrind.core.model.formula.CalculationPolicySpec;
import dev.erst.gridgrind.core.model.formula.CalculationReport;
import dev.erst.gridgrind.core.model.formula.CalculationStrategySpec;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.GridGrindProblemDetail;
import dev.erst.gridgrind.core.problem.GridGrindWarningCode;
import dev.erst.gridgrind.core.problem.RequestWarning;
import dev.erst.gridgrind.core.problem.RequestWarningLocation;
import dev.erst.gridgrind.core.vocabulary.SheetLabel;
import dev.erst.gridgrind.engine.backend.streaming.StreamingWorkbookWriter;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** Calculation-policy execution and problem shaping for request workflows. */
final class CalculationWorkflow {
  private final StreamingCalculationApplier streamingCalculationApplier;

  CalculationWorkflow(StreamingCalculationApplier streamingCalculationApplier) {
    this.streamingCalculationApplier =
        Objects.requireNonNull(
            streamingCalculationApplier, "streamingCalculationApplier must not be null");
  }

  CalculationExecutionOutcome executeCalculationPolicy(
      XssfWorkbook workbook, WorkbookPlan request, ExecutionJournalRecorder journal) {
    return executeCalculationPolicy(workbook, request, journal, null, null);
  }

  CalculationExecutionOutcome executeCalculationPolicy(
      XssfWorkbook workbook,
      WorkbookPlan request,
      ExecutionJournalRecorder journal,
      @Nullable FormulaOriginTracker formulaOrigins,
      dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.@Nullable StepReference
          surfacedAtStep) {
    return executeCalculationPolicy(
        workbook, request, request.calculationPolicy(), journal, formulaOrigins, surfacedAtStep);
  }

  CalculationExecutionOutcome executeCalculationPolicy(
      XssfWorkbook workbook,
      WorkbookPlan request,
      CalculationPolicySpec calculationPolicy,
      ExecutionJournalRecorder journal,
      @Nullable FormulaOriginTracker formulaOrigins,
      dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.@Nullable StepReference
          surfacedAtStep) {
    Objects.requireNonNull(workbook, "workbook must not be null");
    Objects.requireNonNull(request, "request must not be null");
    Objects.requireNonNull(calculationPolicy, "calculationPolicy must not be null");
    Objects.requireNonNull(journal, "journal must not be null");
    CalculationPolicySpec policy = calculationPolicy;
    CalculationPolicySpec effectivePolicy = CalculationPolicyExecutor.normalize(policy);
    boolean edited =
        request.steps().stream()
            .anyMatch(dev.erst.gridgrind.core.plan.MutationStep.class::isInstance);
    if (effectivePolicy.isDefault() && (!edited || !workbook.formulas().containsFormula())) {
      journal.markCalculationPreflightNotRequested();
      journal.markCalculationExecutionNotRequested();
      return new CalculationExecutionOutcome(
          CalculationPolicyExecutor.notRequestedReport(effectivePolicy), Optional.empty());
    }

    Optional<CalculationReport.Preflight> preflightReport = Optional.empty();
    var preflight = CalculationPolicyExecutor.PreflightOutcome.empty();
    if (!(effectivePolicy.effectiveStrategy() instanceof CalculationStrategySpec.DoNotCalculate)
        && !(effectivePolicy.effectiveStrategy()
            instanceof CalculationStrategySpec.ClearCachesOnly)) {
      ExecutionJournalRecorder.PhaseHandle preflightPhase = journal.beginCalculationPreflight();
      preflight = CalculationPolicyExecutor.preflight(workbook, effectivePolicy);
      preflightReport = preflight.report();
      if (preflight.failure().isPresent()) {
        CalculationPolicyExecutor.FailureDetail failure = preflight.failure().orElseThrow();
        GridGrindProblemDetail.Problem problem =
            calculationProblemFor(request, failure, formulaOrigins, surfacedAtStep);
        preflightPhase.fail(problem.code());
        return new CalculationExecutionOutcome(
            CalculationPolicyExecutor.report(
                effectivePolicy,
                preflightReport,
                new CalculationReport.Execution(
                    CalculationExecutionStatus.FAILED,
                    0,
                    false,
                    false,
                    Optional.of(failure.message()))),
            Optional.of(problem));
      }
      preflightPhase.succeed();
    } else {
      journal.markCalculationPreflightNotRequested();
    }

    ExecutionJournalRecorder.PhaseHandle executionPhase = journal.beginCalculationExecution();
    CalculationPolicyExecutor.ExecutionOutcome execution =
        CalculationPolicyExecutor.execute(workbook, effectivePolicy, preflight, edited);
    CalculationReport report =
        CalculationPolicyExecutor.report(effectivePolicy, preflightReport, execution.report());
    if (execution.failure().isPresent()) {
      GridGrindProblemDetail.Problem problem =
          calculationProblemFor(
              request, execution.failure().orElseThrow(), formulaOrigins, surfacedAtStep);
      executionPhase.fail(problem.code());
      return new CalculationExecutionOutcome(report, Optional.of(problem));
    }
    executionPhase.succeed();
    return new CalculationExecutionOutcome(
        report, Optional.empty(), formulaWarnings(preflightReport));
  }

  CalculationExecutionOutcome executeStreamingCalculationPolicy(
      StreamingWorkbookWriter writer, WorkbookPlan request, ExecutionJournalRecorder journal) {
    Objects.requireNonNull(writer, "writer must not be null");
    Objects.requireNonNull(request, "request must not be null");
    Objects.requireNonNull(journal, "journal must not be null");
    CalculationPolicySpec policy = request.calculationPolicy();
    CalculationPolicySpec effectivePolicy = CalculationPolicyExecutor.normalize(policy);
    if (effectivePolicy.isDefault()) {
      journal.markCalculationPreflightNotRequested();
      journal.markCalculationExecutionNotRequested();
      return new CalculationExecutionOutcome(
          CalculationPolicyExecutor.notRequestedReport(effectivePolicy), Optional.empty());
    }
    journal.markCalculationPreflightNotRequested();
    ExecutionJournalRecorder.PhaseHandle executionPhase = journal.beginCalculationExecution();
    try {
      streamingCalculationApplier.apply(writer);
      executionPhase.succeed();
      return new CalculationExecutionOutcome(
          CalculationPolicyExecutor.report(
              effectivePolicy,
              Optional.empty(),
              new CalculationReport.Execution(
                  CalculationExecutionStatus.SUCCEEDED, 0, false, true)),
          Optional.empty());
    } catch (RuntimeException exception) {
      GridGrindProblemDetail.Problem problem =
          GridGrindProblems.fromException(
              exception,
              calculationContextFor(request, CalculationPolicyExecutor.Phase.EXECUTION, null));
      executionPhase.fail(problem.code());
      return new CalculationExecutionOutcome(
          CalculationPolicyExecutor.report(
              effectivePolicy,
              Optional.empty(),
              new CalculationReport.Execution(
                  CalculationExecutionStatus.FAILED,
                  0,
                  false,
                  false,
                  Optional.of(GridGrindProblems.messageFor(exception)))),
          Optional.of(problem));
    }
  }

  GridGrindProblemDetail.Problem calculationProblemFor(
      WorkbookPlan request, CalculationPolicyExecutor.FailureDetail failure) {
    return calculationProblemFor(request, failure, null, null);
  }

  GridGrindProblemDetail.Problem calculationProblemFor(
      WorkbookPlan request,
      CalculationPolicyExecutor.FailureDetail failure,
      @Nullable FormulaOriginTracker formulaOrigins,
      dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.@Nullable StepReference
          surfacedAtStep) {
    java.util.Optional<dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.StepReference>
        formulaAuthor =
            formulaOrigins == null
                    || failure.sheetName() == null
                    || failure.address() == null
                    || failure.formula() == null
                ? java.util.Optional.empty()
                : formulaOrigins.originFor(failure.sheetName(), failure.address());
    if (formulaAuthor.isPresent()) {
      dev.erst.gridgrind.core.problem.ProblemContext.ExecuteStep context =
          new dev.erst.gridgrind.core.problem.ProblemContext.ExecuteStep(
              ExecutionRequestPaths.requestShape(request),
              formulaAuthor.orElseThrow(),
              failureLocation(failure),
              surfacedAtStep == null || surfacedAtStep.equals(formulaAuthor.orElseThrow())
                  ? java.util.Optional.empty()
                  : java.util.Optional.of(surfacedAtStep));
      if (failure.exception() != null) {
        return GridGrindProblems.fromException(failure.exception(), context);
      }
      return GridGrindProblems.problem(
          Objects.requireNonNull(failure.code(), "failure.code must not be null"),
          failure.message(),
          context,
          (Throwable) null);
    }
    if (failure.exception() != null) {
      return GridGrindProblems.fromException(
          failure.exception(), calculationContextFor(request, failure.phase(), failure));
    }
    return GridGrindProblems.problem(
        Objects.requireNonNull(failure.code(), "failure.code must not be null"),
        failure.message(),
        calculationContextFor(request, failure.phase(), failure),
        (Throwable) null);
  }

  private static List<RequestWarning> formulaWarnings(
      Optional<CalculationReport.Preflight> preflightReport) {
    return preflightReport.stream()
        .flatMap(report -> report.formulas().stream())
        .filter(capability ->
            capability.capability()
                != dev.erst.gridgrind.core.model.formula.FormulaCapabilityKind.EVALUABLE_NOW)
        .map(capability ->
            new RequestWarning(
                GridGrindWarningCode.FORMULA_NOT_EVALUATED,
                new RequestWarningLocation.FormulaCell(
                    new SheetLabel(capability.cell().sheetName().value()),
                    capability.cell().address().value(),
                    capability.formula()),
                capability
                    .message()
                    .orElse("Formula was not evaluated by the configured strategy.")))
        .toList();
  }

  dev.erst.gridgrind.core.problem.ProblemContext.ExecuteCalculation calculationContextFor(
      WorkbookPlan request,
      CalculationPolicyExecutor.Phase phase,
      CalculationPolicyExecutor.@Nullable FailureDetail failure) {
    return switch (phase) {
      case PREFLIGHT ->
          new dev.erst.gridgrind.core.problem.ProblemContext.ExecuteCalculation.Preflight(
              ExecutionRequestPaths.requestShape(request), failureLocation(failure));
      case EXECUTION ->
          new dev.erst.gridgrind.core.problem.ProblemContext.ExecuteCalculation.Execution(
              ExecutionRequestPaths.requestShape(request), failureLocation(failure));
    };
  }

  private static dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.ProblemLocation
      failureLocation(CalculationPolicyExecutor.@Nullable FailureDetail failure) {
    if (failure == null || failure.sheetName() == null || failure.address() == null) {
      return dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.ProblemLocation
          .unknown();
    }
    var sheet = new SheetLabel(failure.sheetName());
    return failure.formula() == null
        ? dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.ProblemLocation.cell(
            sheet, failure.address())
        : dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.ProblemLocation
            .formulaCell(sheet, failure.address(), failure.formula());
  }

  record CalculationExecutionOutcome(
      CalculationReport report,
      Optional<GridGrindProblemDetail.Problem> failure,
      List<RequestWarning> warnings) {
    CalculationExecutionOutcome {
      Objects.requireNonNull(report, "report must not be null");
      failure = Objects.requireNonNullElseGet(failure, Optional::empty);
      warnings = List.copyOf(Objects.requireNonNullElseGet(warnings, List::of));
    }

    CalculationExecutionOutcome(
        CalculationReport report, Optional<GridGrindProblemDetail.Problem> failure) {
      this(report, failure, List.of());
    }
  }
}
