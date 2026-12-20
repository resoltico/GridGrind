package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.AcceptancePolicy;
import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.ExecutionModeSpec;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import java.util.List;
import java.util.Objects;
import org.jspecify.annotations.Nullable;

/** Validates that the authored execution mode can meet every host-owned acceptance requirement. */
final class HostAcceptancePolicyValidator {
  private HostAcceptancePolicyValidator() {}

  static List<HostAcceptancePolicyViolationException> violations(
      WorkbookPlan request, ExecutionGrant executionGrant) {
    Objects.requireNonNull(request, "request must not be null");
    ExecutionGrant grant =
        Objects.requireNonNull(executionGrant, "executionGrant must not be null");
    return switch (grant.acceptancePolicy()) {
      case AcceptancePolicy.MinimumOnly _ -> List.of();
      case AcceptancePolicy.RequireAll requireAll -> violationsFor(requireAll, request);
    };
  }

  private static List<HostAcceptancePolicyViolationException> violationsFor(
      AcceptancePolicy.RequireAll requireAll, WorkbookPlan request) {
    for (AcceptancePolicy.Requirement requirement : requireAll.requirements()) {
      String message =
          switch (requirement) {
            case AcceptancePolicy.Requirement.PreserveInspectionFacts _ ->
                fullXssfViolation(
                    request, "host semantic preservation requires execution.mode.type=FULL_XSSF");
            case AcceptancePolicy.Requirement.PreserveOpaqueOoxmlParts _ ->
                opaquePartPreservationViolation(request);
            case AcceptancePolicy.Requirement.RequireCalculation _ ->
                request.calculationPolicy().effectiveStrategy()
                        instanceof
                        dev.erst.gridgrind.core.model.formula.CalculationStrategySpec
                            .ClearCachesOnly
                    ? "Host-required calculation conflicts with CLEAR_CACHES_ONLY."
                    : fullXssfViolation(
                        request, "host calculation requires execution.mode.type=FULL_XSSF");
            case AcceptancePolicy.Requirement.TerminalAssertions _ -> null;
          };
      if (message != null) {
        return List.of(new HostAcceptancePolicyViolationException(message));
      }
    }
    return List.of();
  }

  private static @Nullable String opaquePartPreservationViolation(WorkbookPlan request) {
    String fullXssfViolation =
        fullXssfViolation(
            request, "host opaque-part preservation requires execution.mode.type=FULL_XSSF");
    if (fullXssfViolation != null) {
      return fullXssfViolation;
    }
    if (!(request.source() instanceof WorkbookPlan.WorkbookSource.ExistingFile existingFile)) {
      return "host opaque-part preservation requires an unencrypted EXISTING source workbook";
    }
    if (existingFile.security().isPresent()) {
      return "host opaque-part preservation does not support encrypted source workbooks";
    }
    if (request.persistence() instanceof WorkbookPlan.WorkbookPersistence.None) {
      return "host opaque-part preservation requires a persisted workbook artifact";
    }
    return null;
  }

  private static @Nullable String fullXssfViolation(WorkbookPlan request, String message) {
    return request.execution().mode() instanceof ExecutionModeSpec.FullXssf ? null : message;
  }
}
