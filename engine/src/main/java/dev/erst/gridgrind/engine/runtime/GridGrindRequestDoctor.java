package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.GridGrindProblemDetail;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestInput;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.core.problem.RequestWarning;
import dev.erst.gridgrind.engine.api.GridGrindAdmission;
import dev.erst.gridgrind.engine.api.GridGrindAdmission.Admitted;
import dev.erst.gridgrind.engine.api.GridGrindEngine;
import dev.erst.gridgrind.engine.poi.NativeInvocationContext;
import java.util.List;
import java.util.Objects;

/** Runs contract-derived linting for one authored request without mutating workbook sources. */
public final class GridGrindRequestDoctor {
  private final NativeInvocationContext nativeContext;

  /** Creates the production doctor backed by the same request validator used for execution. */
  public GridGrindRequestDoctor(NativeInvocationContext context) {
    this.nativeContext = Objects.requireNonNull(context);
  }

  /** Preflights only an already admitted request. */
  public RequestDoctorReport diagnose(Admitted admitted, ExecutionInputBindings inputs) {
    return within(() -> diagnoseBound(admitted, inputs));
  }

  /** Diagnoses tolerant authored input and closes the invocation before returning its report. */
  public RequestDoctorReport diagnose(RequestIntake analysis, RequestInput input) {
    return within(() -> GridGrindEngine.admit(analysis, input).report());
  }

  /** Diagnoses authored input with host bindings and invocation-owned native preflight. */
  public RequestDoctorReport diagnose(
      RequestIntake analysis, RequestInput input, ExecutionInputBindings inputs) {
    return within(() -> diagnoseDecision(GridGrindEngine.admit(analysis, input), inputs));
  }

  /** Diagnoses a complete plan without source preflight. */
  public RequestDoctorReport diagnose(WorkbookPlan request) {
    return within(() -> GridGrindEngine.admit(request).report());
  }

  /** Diagnoses a complete plan with host-bound source preflight. */
  public RequestDoctorReport diagnose(WorkbookPlan request, ExecutionInputBindings inputs) {
    return within(() -> diagnoseDecision(GridGrindEngine.admit(request), inputs));
  }

  private RequestDoctorReport diagnoseDecision(
      GridGrindAdmission decision, ExecutionInputBindings inputs) {
    return decision instanceof Admitted admitted
        ? diagnoseBound(admitted, inputs)
        : decision.report();
  }

  private RequestDoctorReport within(java.util.function.Supplier<RequestDoctorReport> work) {
    nativeContext.requireOpen();
    RequestDoctorReport report;
    try {
      report = work.get();
    } catch (RuntimeException | Error primary) {
      nativeContext.closePreserving(primary);
      throw primary;
    }
    try {
      nativeContext.close();
      return report;
    } catch (RuntimeException cleanup) {
      var problems = new java.util.ArrayList<>(report.problems());
      problems.add(
          GridGrindProblems.problem(
              dev.erst.gridgrind.core.problem.GridGrindProblemCode.INTERNAL_ERROR,
              "Native execution context cleanup failed.",
              new dev.erst.gridgrind.core.problem.ProblemContext.ExecuteRequest(
                  dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestShape
                      .unknown()),
              cleanup));
      return RequestDoctorReport.invalid(report.summary(), report.warnings(), problems);
    }
  }

  private RequestDoctorReport diagnoseBound(Admitted admitted, ExecutionInputBindings bindings) {
    var report = admitted.report();
    List<RequestWarning> warnings = new java.util.ArrayList<>(report.warnings());
    List<GridGrindProblemDetail.Problem> problems = new java.util.ArrayList<>();
    ExecutionInputBindings boundInputs = bindings.forRun();
    dev.erst.gridgrind.engine.backend.xssf.WorkbookTempScope.call(
        boundInputs.tempFileFactory()::createTempFile,
        () -> {
          try (ExecutionSession _ = boundInputs.session()) {
            var preflight = RequestPreflight.verify(admitted, boundInputs);
            problems.addAll(preflight.problems());
            warnings.addAll(preflight.warnings());
          } catch (java.io.IOException cleanup) {
            problems.add(
                GridGrindProblems.fromException(
                    cleanup,
                    new dev.erst.gridgrind.core.problem.ProblemContext.ExecuteRequest(
                        ExecutionRequestPaths.requestShape(admitted.plan()))));
          }
          return Boolean.TRUE;
        });
    if (!problems.isEmpty())
      return RequestDoctorReport.invalid(report.summary(), warnings, problems);
    if (!warnings.isEmpty())
      return RequestDoctorReport.warnings(report.summary().orElseThrow(), warnings);
    return report;
  }
}
