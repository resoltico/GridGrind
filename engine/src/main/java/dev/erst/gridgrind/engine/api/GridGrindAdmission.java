package dev.erst.gridgrind.engine.api;

import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import java.util.Objects;
import java.util.Optional;
import java.util.concurrent.atomic.AtomicBoolean;

/** Result of checking only the authored request and its retained source locations. */
public sealed interface GridGrindAdmission
    permits GridGrindAdmission.Admitted, GridGrindAdmission.Refused, GridGrindAdmission.Partial {
  /** Returns the ordered static findings and request summary. */
  RequestDoctorReport report();

  /** Static admission for one invocation. Host permissions and resources are checked separately. */
  final class Admitted implements GridGrindAdmission {
    private final WorkbookPlan plan;
    private final Optional<RequestIntake> intake;
    private final RequestDoctorReport report;
    private final AtomicBoolean entered = new AtomicBoolean();

    Admitted(WorkbookPlan plan, Optional<RequestIntake> intake, RequestDoctorReport report) {
      this.plan = plan;
      this.intake = intake;
      this.report = report;
    }

    /** Returns the canonical authored plan. */
    public WorkbookPlan plan() {
      return plan;
    }

    /** Returns the original intake when JSON locations are available. */
    public Optional<RequestIntake> intake() {
      return intake;
    }

    /** Returns the admitted plan's standard-input requirement. */
    public boolean requiresStandardInput() {
      return report.summary().orElseThrow().requiresStandardInputBinding();
    }

    @Override
    public RequestDoctorReport report() {
      return report;
    }

    void enter() {
      if (!entered.compareAndSet(false, true)) {
        throw new IllegalStateException("Request admission has already been used.");
      }
    }
  }

  /** A complete plan with independently established static refusals. */
  record Refused(WorkbookPlan plan, RequestDoctorReport report) implements GridGrindAdmission {
    public Refused {
      Objects.requireNonNull(plan);
      Objects.requireNonNull(report);
    }
  }

  /** Intake with no complete plan, including findings from independently valid fragments. */
  record Partial(RequestDoctorReport report) implements GridGrindAdmission {
    public Partial {
      Objects.requireNonNull(report);
    }
  }
}
