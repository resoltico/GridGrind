package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.plan.ExecutionModeSpec;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.DiagnosticOrder;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.GridGrindProblemDetail;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces;
import dev.erst.gridgrind.core.problem.RequestBoundFragments;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.core.validation.WorkbookStaticRequest;
import dev.erst.gridgrind.core.validation.WorkbookStaticRequestContract;
import dev.erst.gridgrind.core.validation.WorkbookStaticStep;
import dev.erst.gridgrind.core.validation.WorkbookStaticViolation;
import dev.erst.gridgrind.engine.api.GridGrindProblems;
import dev.erst.gridgrind.engine.api.GridGrindRequestAnalysisProblems;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import java.util.Optional;

/**
 * Single phase-three static validator for complete plans and tolerant partial request analyses.
 *
 * <p>A rule runs only after all of the fragments it reads are bound. This intentionally retains
 * valid sibling steps while suppressing speculative secondary diagnostics beneath malformed
 * fragments.
 */
public final class StaticRequestValidator {
  private StaticRequestValidator() {}

  /** Reports static findings for a canonical plan. */
  public static RequestDoctorReport inspect(WorkbookPlan plan) {
    return report(plan, validate(plan));
  }

  /** Reports independently provable findings and original locations for tolerant intake. */
  public static RequestDoctorReport inspect(
      RequestIntake intake, ProblemContextRequestSurfaces.RequestInput input) {
    var problems = validate(intake, input);
    return intake
        .completePlan()
        .map(plan -> report(plan, problems))
        .orElseGet(() -> RequestDoctorReport.invalid(Optional.empty(), List.of(), problems));
  }

  private static RequestDoctorReport report(
      WorkbookPlan plan, List<GridGrindProblemDetail.Problem> problems) {
    var summary = summaryFor(plan);
    var warnings = GridGrindRequestWarnings.collect(plan);
    if (!problems.isEmpty()) return RequestDoctorReport.invalid(summary, warnings, problems);
    if (!warnings.isEmpty()) return RequestDoctorReport.warnings(summary, warnings);
    return RequestDoctorReport.clean(summary);
  }

  private static RequestDoctorReport.Summary summaryFor(WorkbookPlan request) {
    Objects.requireNonNull(request, "request must not be null");
    ExecutionModeSpec executionMode = request.effectiveExecutionMode();
    WorkbookPlan.StepPartition stepPartition = request.stepPartition();
    int mutationStepCount = stepPartition.mutations().size();
    int assertionStepCount = stepPartition.assertions().size();
    int inspectionStepCount = stepPartition.inspections().size();
    return new RequestDoctorReport.Summary(
        ExecutionRequestPaths.reqSourceType(request),
        ExecutionRequestPaths.reqPersistenceType(request),
        executionMode.modeType(),
        request.calculationPolicy().effectiveStrategy().strategyType(),
        request.calculationPolicy().markRecalculateOnOpen(),
        SourceBackedPlanResolver.requiresStandardInput(request),
        request.steps().size(),
        mutationStepCount,
        assertionStepCount,
        inspectionStepCount);
  }

  static List<GridGrindProblemDetail.Problem> validate(
      RequestIntake analysis, ProblemContextRequestSurfaces.RequestInput requestInput) {
    Objects.requireNonNull(analysis, "analysis must not be null");
    Objects.requireNonNull(requestInput, "requestInput must not be null");
    List<GridGrindProblemDetail.Problem> problems =
        new ArrayList<>(GridGrindRequestAnalysisProblems.project(analysis, requestInput));
    RequestBoundFragments fragments = analysis.boundFragments();
    addContractViolations(
        problems,
        partialRequest(fragments),
        requestShape(fragments),
        java.util.Optional.of(analysis));
    return DiagnosticOrder.problems(problems);
  }

  static List<GridGrindProblemDetail.Problem> validate(WorkbookPlan request) {
    Objects.requireNonNull(request, "request must not be null");
    return DiagnosticOrder.problems(validatePlanRules(request, java.util.Optional.empty()));
  }

  private static List<GridGrindProblemDetail.Problem> validatePlanRules(
      WorkbookPlan request, java.util.Optional<RequestIntake> analysis) {
    List<GridGrindProblemDetail.Problem> problems = new ArrayList<>();
    addContractViolations(
        problems,
        WorkbookStaticRequestContract.from(request),
        ExecutionRequestPaths.requestShape(request),
        analysis);
    return List.copyOf(problems);
  }

  private static void addContractViolations(
      List<GridGrindProblemDetail.Problem> problems,
      WorkbookStaticRequest request,
      ProblemContextRequestSurfaces.RequestShape requestShape,
      java.util.Optional<RequestIntake> analysis) {
    for (WorkbookStaticViolation violation : WorkbookStaticRequestContract.validate(request)) {
      problems.add(
          staticProblem(requestShape, analysis, violation.jsonPath(), violation.message()));
    }
  }

  private static WorkbookStaticRequest partialRequest(RequestBoundFragments fragments) {
    return new WorkbookStaticRequest(
        fragments.source(),
        fragments.persistence(),
        fragments.execution(),
        fragments.steps().orElseGet(List::of).stream()
            .map(step -> new WorkbookStaticStep(step.index(), step.value()))
            .toList());
  }

  private static GridGrindProblemDetail.Problem staticProblem(
      ProblemContextRequestSurfaces.RequestShape requestShape,
      java.util.Optional<RequestIntake> analysis,
      String jsonPath,
      String message) {
    ProblemContext.ValidateRequest context = new ProblemContext.ValidateRequest(requestShape);
    if (analysis.isPresent()) {
      context = context.withJson(analysis.orElseThrow().jsonLocationAt(jsonPath));
    }
    return GridGrindProblems.problem(
        GridGrindProblemCode.INVALID_REQUEST, message, context, List.of());
  }

  private static ProblemContextRequestSurfaces.RequestShape requestShape(
      RequestBoundFragments fragments) {
    return requestShape(fragments.source(), fragments.persistence());
  }

  private static ProblemContextRequestSurfaces.RequestShape requestShape(
      java.util.Optional<WorkbookPlan.WorkbookSource> source,
      java.util.Optional<WorkbookPlan.WorkbookPersistence> persistence) {
    if (source.isEmpty() || persistence.isEmpty()) {
      return ProblemContextRequestSurfaces.RequestShape.unknown();
    }
    return ProblemContextRequestSurfaces.RequestShape.forSourceAndPersistence(
        source.orElseThrow(), persistence.orElseThrow());
  }
}
