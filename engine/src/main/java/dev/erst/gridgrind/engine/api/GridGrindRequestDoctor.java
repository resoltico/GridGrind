package dev.erst.gridgrind.engine.api;

import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestInput;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import java.util.Objects;

/** Transport-neutral request-doctor surface for one authored workbook plan. */
@FunctionalInterface
public interface GridGrindRequestDoctor {
  /** Performs bound preflight on an admitted request. */
  RequestDoctorReport diagnose(GridGrindAdmission.Admitted admitted, GridGrindRequestInputs inputs);

  /** Returns every static finding available from one tolerant request analysis. */
  default RequestDoctorReport diagnose(RequestIntake analysis, RequestInput requestInput) {
    return GridGrindEngine.admit(analysis, requestInput).report();
  }

  /** Returns static and non-mutating preflight findings for one tolerant request analysis. */
  default RequestDoctorReport diagnose(
      RequestIntake analysis, RequestInput requestInput, GridGrindRequestInputs inputs) {
    return diagnoseAdmission(GridGrindEngine.admit(analysis, requestInput), inputs);
  }

  /** Returns one machine-readable lint report for the supplied request. */
  default RequestDoctorReport diagnose(WorkbookPlan request) {
    return GridGrindEngine.admit(request).report();
  }

  /** Admits the plan and performs non-mutating preflight with the supplied host capabilities. */
  default RequestDoctorReport diagnose(WorkbookPlan request, GridGrindRequestInputs inputs) {
    return diagnoseAdmission(GridGrindEngine.admit(request), inputs);
  }

  private RequestDoctorReport diagnoseAdmission(
      GridGrindAdmission decision, GridGrindRequestInputs inputs) {
    Objects.requireNonNull(inputs);
    return decision instanceof GridGrindAdmission.Admitted admitted
        ? diagnose(admitted, inputs)
        : decision.report();
  }

  /** Returns a doctor that rejects null delegates up front. */
  static GridGrindRequestDoctor requireNonNull(GridGrindRequestDoctor doctor) {
    return Objects.requireNonNull(doctor, "doctor must not be null");
  }
}
