package dev.erst.gridgrind.engine.api;

import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestInput;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.engine.bootstrap.NativeProviderInvocation;
import dev.erst.gridgrind.engine.runtime.StaticRequestValidator;
import java.util.Objects;
import java.util.Optional;

/** Factory for the engine's published admission, execution and diagnostic entry points. */
public final class GridGrindEngine {
  private static final GridGrindRequestExecutor REQUEST_EXECUTOR =
      (admitted, inputs, sink) -> {
        Objects.requireNonNull(inputs);
        Objects.requireNonNull(sink);
        admitted.enter();
        return NativeProviderInvocation.create(GridGrindRequestExecutor.class)
            .execute(admitted, inputs, sink);
      };
  private static final GridGrindRequestDoctor REQUEST_DOCTOR =
      (admitted, inputs) -> {
        Objects.requireNonNull(inputs);
        admitted.enter();
        return NativeProviderInvocation.create(GridGrindRequestDoctor.class)
            .diagnose(admitted, inputs);
      };

  private GridGrindEngine() {}

  /**
   * Evaluates static rules and preserves any authored locations, without acquiring host resources.
   */
  public static GridGrindAdmission admit(RequestIntake intake, RequestInput input) {
    var report = StaticRequestValidator.inspect(intake, input);
    return intake
        .completePlan()
        .<GridGrindAdmission>map(plan ->
            report.valid()
                ? new GridGrindAdmission.Admitted(plan, Optional.of(intake), report)
                : new GridGrindAdmission.Refused(plan, report))
        .orElseGet(() -> new GridGrindAdmission.Partial(report));
  }

  /** Evaluates static rules for an already canonical Java plan. */
  public static GridGrindAdmission admit(WorkbookPlan plan) {
    var report = StaticRequestValidator.inspect(plan);
    return report.valid()
        ? new GridGrindAdmission.Admitted(plan, Optional.empty(), report)
        : new GridGrindAdmission.Refused(plan, report);
  }

  /** Returns the reusable execution port; an admitted invocation owns its native realm. */
  public static GridGrindRequestExecutor requestExecutor() {
    return REQUEST_EXECUTOR;
  }

  /** Returns the reusable doctor port; bound preflight owns its native realm. */
  public static GridGrindRequestDoctor requestDoctor() {
    return REQUEST_DOCTOR;
  }
}
