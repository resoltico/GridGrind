package dev.erst.gridgrind.core.model.formula;

import dev.erst.gridgrind.core.metadata.CatalogType;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.vocabulary.TextValidation;
import java.util.List;
import java.util.Objects;
import java.util.Optional;

/**
 * Structured response-side report for explicit formula calculation policy, preflight, and
 * execution.
 */
@CatalogType(
    id = "CalculationReport",
    summary =
        "Structured calculation policy, preflight classification, and execution outcome returned on every success and failure response.",
    displayOrder = 12)
public record CalculationReport(
    Optional<CalculationPolicySpec> policy, Optional<Preflight> preflight, Execution execution) {
  public CalculationReport {
    Objects.requireNonNull(policy, "policy must not be null");
    preflight = Objects.requireNonNullElseGet(preflight, Optional::empty);
    Objects.requireNonNull(execution, "execution must not be null");
  }

  /** Creates one calculation report without a preflight section. */
  public CalculationReport(CalculationPolicySpec policy, Execution execution) {
    this(policy, Optional.empty(), execution);
  }

  /** Creates one calculation report with a concrete preflight section. */
  public CalculationReport(CalculationPolicySpec policy, Preflight preflight, Execution execution) {
    this(policy, Optional.of(preflight), execution);
  }

  /** Omits a default policy, whose fields would otherwise serialize as an empty object. */
  public CalculationReport(
      CalculationPolicySpec policy, Optional<Preflight> preflight, Execution execution) {
    this(
        Objects.requireNonNull(policy, "policy must not be null").isDefault()
            ? Optional.empty()
            : Optional.of(policy),
        preflight,
        execution);
  }

  /** Returns the default report emitted when calculation was not requested. */
  public static CalculationReport notRequested() {
    return new CalculationReport(
        CalculationPolicySpec.defaults(),
        new Execution(CalculationExecutionStatus.NOT_REQUESTED, 0, false, false, Optional.empty()));
  }

  /** Structured preflight report emitted before any server-side calculation attempt. */
  @CatalogType(
      id = "CalculationPreflightReport",
      summary = "Formula capability classification captured before server-side evaluation begins.",
      displayOrder = 13)
  public record Preflight(
      Scope scope,
      int checkedFormulaCount,
      Summary summary,
      List<FormulaCapability> formulas,
      Optional<List<TargetFailure>> targetFailures) {
    public Preflight {
      Objects.requireNonNull(scope, "scope must not be null");
      if (checkedFormulaCount < 0) {
        throw new IllegalArgumentException("checkedFormulaCount must be >= 0");
      }
      Objects.requireNonNull(summary, "summary must not be null");
      formulas = copyValues(formulas, "formulas");
      targetFailures =
          Objects.requireNonNull(targetFailures, "targetFailures must not be null")
              .map(failures -> copyValues(failures, "targetFailures"));
      if (targetFailures.isPresent()
          && (scope != Scope.TARGETS || targetFailures.orElseThrow().isEmpty())) {
        throw new IllegalArgumentException(
            "targetFailures requires a nonempty list in TARGETS preflight");
      }
      if (checkedFormulaCount != formulas.size()) {
        throw new IllegalArgumentException("checkedFormulaCount must equal formulas.size()");
      }
      if (summary.evaluableNowCount()
              + summary.unevaluableNowCount()
              + summary.unparseableByPoiCount()
          != checkedFormulaCount) {
        throw new IllegalArgumentException("summary counts must add up to checkedFormulaCount");
      }
    }
  }

  /** A requested calculation target that did not bind to a unique formula cell. */
  @CatalogType(
      id = "CalculationTargetFailure",
      summary = "A missing, non-formula, ambiguous or duplicate target rejected during preflight.",
      displayOrder = 16)
  public record TargetFailure(
      FormulaCellTarget cell, GridGrindProblemCode problemCode, String message) {
    public TargetFailure {
      Objects.requireNonNull(cell, "cell must not be null");
      Objects.requireNonNull(problemCode, "problemCode must not be null");
      TextValidation.requireNonBlank(message, "message");
    }
  }

  /** Workbook-wide or target-list preflight scope. */
  public enum Scope {
    WORKBOOK,
    TARGETS
  }

  /** Aggregate capability counts for one calculation preflight run. */
  @CatalogType(
      id = "CalculationPreflightSummary",
      summary = "Aggregate counts for evaluable, unevaluable, and unparseable formulas.",
      displayOrder = 14)
  public record Summary(int evaluableNowCount, int unevaluableNowCount, int unparseableByPoiCount) {
    public Summary {
      if (evaluableNowCount < 0 || unevaluableNowCount < 0 || unparseableByPoiCount < 0) {
        throw new IllegalArgumentException("summary counts must be >= 0");
      }
    }
  }

  /** One classified formula capability entry returned by calculation preflight. */
  @CatalogType(
      id = "FormulaCapabilityReport",
      summary = "One classified formula-cell capability entry from calculation preflight.",
      displayOrder = 16)
  public record FormulaCapability(
      FormulaCellTarget cell,
      String formula,
      FormulaCapabilityKind capability,
      Optional<GridGrindProblemCode> problemCode,
      Optional<String> message) {
    public FormulaCapability {
      Objects.requireNonNull(cell, "cell must not be null");
      TextValidation.requireNonBlank(formula, "formula");
      Objects.requireNonNull(capability, "capability must not be null");
      problemCode = Objects.requireNonNullElseGet(problemCode, Optional::empty);
      message = normalizeOptional(message, "message");
      if (capability == FormulaCapabilityKind.EVALUABLE_NOW && problemCode.isPresent()) {
        throw new IllegalArgumentException(
            "problemCode is not permitted for EVALUABLE_NOW formulas");
      }
      if (capability == FormulaCapabilityKind.EVALUABLE_NOW && message.isPresent()) {
        throw new IllegalArgumentException("message is not permitted for EVALUABLE_NOW formulas");
      }
      if (capability != FormulaCapabilityKind.EVALUABLE_NOW && problemCode.isEmpty()) {
        throw new IllegalArgumentException(
            "problemCode must be present for non-evaluable formula capabilities");
      }
    }
  }

  /** Concrete execution outcome for the authored calculation policy. */
  @CatalogType(
      id = "CalculationExecutionReport",
      summary = "Post-execution outcome for the authored calculation policy.",
      displayOrder = 17)
  public record Execution(
      CalculationExecutionStatus status,
      int evaluatedFormulaCount,
      boolean cachesCleared,
      boolean markRecalculateOnOpenApplied,
      Optional<String> message) {
    public Execution {
      Objects.requireNonNull(status, "status must not be null");
      if (evaluatedFormulaCount < 0) {
        throw new IllegalArgumentException("evaluatedFormulaCount must be >= 0");
      }
      message = normalizeOptional(message, "message");
    }

    /** Creates one execution report without a message. */
    public Execution(
        CalculationExecutionStatus status,
        int evaluatedFormulaCount,
        boolean cachesCleared,
        boolean markRecalculateOnOpenApplied) {
      this(
          status,
          evaluatedFormulaCount,
          cachesCleared,
          markRecalculateOnOpenApplied,
          Optional.empty());
    }
  }

  private static <T> List<T> copyValues(List<T> values, String fieldName) {
    Objects.requireNonNull(values, fieldName + " must not be null");
    List<T> copy = new java.util.ArrayList<>(values.size());
    for (T value : values) {
      copy.add(Objects.requireNonNull(value, fieldName + " must not contain nulls"));
    }
    return List.copyOf(copy);
  }

  private static Optional<String> normalizeOptional(Optional<String> value, String fieldName) {
    Optional<String> normalized = Objects.requireNonNullElseGet(value, Optional::empty);
    if (normalized.isPresent()) {
      normalized = Optional.of(TextValidation.requireNonBlank(normalized.orElseThrow(), fieldName));
    }
    return normalized;
  }
}
