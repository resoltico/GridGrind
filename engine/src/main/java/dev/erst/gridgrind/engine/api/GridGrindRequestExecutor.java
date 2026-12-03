package dev.erst.gridgrind.engine.api;

import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.core.result.WorkbookResult;
import java.util.Objects;

/** Transport-neutral execution port for one complete GridGrind request workflow. */
@FunctionalInterface
public interface GridGrindRequestExecutor {
  /** Executes one statically admitted request with independently supplied host capabilities. */
  WorkbookResult execute(
      GridGrindAdmission.Admitted admitted,
      GridGrindRequestInputs inputs,
      GridGrindProgressSink sink);

  /** Admits and executes a canonical plan. */
  default WorkbookResult execute(
      WorkbookPlan request, GridGrindRequestInputs inputs, GridGrindProgressSink sink) {
    return executeAdmission(GridGrindEngine.admit(request), inputs, sink);
  }

  /** Executes the request with explicit authored-input bindings and no live journal sink. */
  default WorkbookResult execute(WorkbookPlan request, GridGrindRequestInputs inputs) {
    return execute(request, inputs, GridGrindProgressSink.NOOP);
  }

  /** Admits analyzed input, retaining authored locations for execution diagnostics. */
  default WorkbookResult execute(
      RequestIntake analysis, GridGrindRequestInputs inputs, GridGrindProgressSink sink) {
    return executeAdmission(
        GridGrindEngine.admit(
            analysis,
            dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestInput
                .standardInput()),
        inputs,
        sink);
  }

  private WorkbookResult executeAdmission(
      GridGrindAdmission admission, GridGrindRequestInputs inputs, GridGrindProgressSink sink) {
    Objects.requireNonNull(inputs);
    Objects.requireNonNull(sink);
    return switch (admission) {
      case GridGrindAdmission.Admitted admitted -> execute(admitted, inputs, sink);
      case GridGrindAdmission.Refused refused ->
          dev.erst.gridgrind.engine.runtime.DefaultGridGrindRequestExecutor.refuse(
              refused.plan(),
              refused.report().problems().getFirst(),
              inputs.workingDirectory(),
              sink);
      case GridGrindAdmission.Partial _ ->
          throw new IllegalArgumentException("Execution requires a complete request plan.");
    };
  }

  /** Executes one fully bound raw request with no live journal sink. */
  default WorkbookResult execute(RequestIntake analysis, GridGrindRequestInputs inputs) {
    return execute(analysis, inputs, GridGrindProgressSink.NOOP);
  }

  /** Returns an executor that rejects null delegates up front. */
  static GridGrindRequestExecutor requireNonNull(GridGrindRequestExecutor executor) {
    return Objects.requireNonNull(executor, "executor must not be null");
  }
}
