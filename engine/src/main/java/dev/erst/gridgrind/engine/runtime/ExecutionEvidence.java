package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.AcceptancePolicy;
import dev.erst.gridgrind.core.model.formula.CalculationReport;
import dev.erst.gridgrind.core.plan.AssertionResult;
import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.InspectionStep;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.plan.WorkbookStep;
import dev.erst.gridgrind.core.result.WorkbookExecutionEvidence;
import dev.erst.gridgrind.core.result.WorkbookExecutionEvidence.TaskSpecific;
import dev.erst.gridgrind.core.semantics.WorkbookOperationContracts;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import java.util.Optional;

/** Projects only facts established by the execution workflow into the result evidence record. */
final class ExecutionEvidence {
  private ExecutionEvidence() {}

  static WorkbookExecutionEvidence forExecution(
      WorkbookPlan request,
      ExecutionInputBindings bindings,
      CalculationReport calculation,
      List<AssertionResult> planAssertions,
      List<AssertionResult> hostAssertions,
      List<WorkbookExecutionEvidence.Preservation> preservation,
      boolean stagedArtifactVerified) {
    Objects.requireNonNull(request, "request must not be null");
    Objects.requireNonNull(bindings, "bindings must not be null");
    return new WorkbookExecutionEvidence(
        admission(request, bindings),
        stagedArtifactVerified
            ? new WorkbookExecutionEvidence.Structural.Established()
            : new WorkbookExecutionEvidence.Structural.NotEstablished(),
        computational(calculation),
        taskSpecific(
            request,
            bindings.executionGrant().acceptancePolicy(),
            bindings.executionStrategy(),
            planAssertions,
            hostAssertions),
        new WorkbookExecutionEvidence.Presentational.NotAssessed(),
        preservationOrNotRequested(preservation));
  }

  static WorkbookExecutionEvidence forExecution(
      WorkbookPlan request,
      CalculationReport calculation,
      List<AssertionResult> planAssertions,
      List<AssertionResult> hostAssertions,
      List<WorkbookExecutionEvidence.Preservation> preservation,
      boolean stagedArtifactVerified) {
    Objects.requireNonNull(request, "request must not be null");
    return forExecution(
        request,
        WorkbookExecutionEvidence.Admission.empty(),
        calculation,
        planAssertions,
        hostAssertions,
        preservation,
        stagedArtifactVerified);
  }

  private static WorkbookExecutionEvidence forExecution(
      WorkbookPlan request,
      WorkbookExecutionEvidence.Admission admission,
      CalculationReport calculation,
      List<AssertionResult> planAssertions,
      List<AssertionResult> hostAssertions,
      List<WorkbookExecutionEvidence.Preservation> preservation,
      boolean stagedArtifactVerified) {
    Objects.requireNonNull(request, "request must not be null");
    Objects.requireNonNull(admission, "admission must not be null");
    Objects.requireNonNull(calculation, "calculation must not be null");
    return new WorkbookExecutionEvidence(
        admission,
        stagedArtifactVerified
            ? new WorkbookExecutionEvidence.Structural.Established()
            : new WorkbookExecutionEvidence.Structural.NotEstablished(),
        computational(calculation),
        taskSpecific(
            request,
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum(),
            Optional.empty(),
            planAssertions,
            hostAssertions),
        new WorkbookExecutionEvidence.Presentational.NotAssessed(),
        preservationOrNotRequested(preservation));
  }

  private static WorkbookExecutionEvidence.Admission admission(
      WorkbookPlan request, ExecutionInputBindings bindings) {
    List<WorkbookExecutionEvidence.Operation> operations =
        request.steps().stream().map(ExecutionEvidence::operation).distinct().toList();
    List<WorkbookExecutionEvidence.MaterializedInput> inputs =
        bindings.hasRequestPathAccess()
            ? bindings.requestPathAccess().materializedReadIdentities().stream()
                .map(input ->
                    new WorkbookExecutionEvidence.MaterializedInput(
                        input.role(), input.path(), input.byteSize(), input.sha256()))
                .toList()
            : List.of();
    return new WorkbookExecutionEvidence.Admission(
        operations, inputs, bindings.executionStrategy());
  }

  private static WorkbookExecutionEvidence.Operation operation(WorkbookStep step) {
    Object operation =
        switch (step) {
          case MutationStep mutation -> mutation.action();
          case AssertionStep assertion -> assertion.assertion();
          case InspectionStep inspection -> inspection.query();
        };
    var semantics = WorkbookOperationContracts.semanticsFor(operation);
    return new WorkbookExecutionEvidence.Operation(
        switch (step) {
          case MutationStep mutation -> mutation.action().actionType();
          case AssertionStep assertion -> assertion.assertion().assertionType();
          case InspectionStep inspection -> inspection.query().queryType();
        },
        semantics.effects());
  }

  private static WorkbookExecutionEvidence.Computational computational(
      CalculationReport calculation) {
    return switch (calculation.execution().status()) {
      case NOT_REQUESTED -> new WorkbookExecutionEvidence.Computational.NotRequested();
      case SUCCEEDED -> new WorkbookExecutionEvidence.Computational.Established();
      case SKIPPED, DEFERRED, FAILED -> new WorkbookExecutionEvidence.Computational.Unestablished();
    };
  }

  private static TaskSpecific taskSpecific(
      WorkbookPlan request,
      AcceptancePolicy policy,
      Optional<WorkbookExecutionEvidence.ExecutionStrategy> strategy,
      List<AssertionResult> planAssertions,
      List<AssertionResult> hostAssertions) {
    List<TaskSpecific.Assertion> evidence = new ArrayList<>();
    var authored =
        request.steps().stream()
            .filter(AssertionStep.class::isInstance)
            .map(AssertionStep.class::cast)
            .toList();
    addAssertions(
        evidence,
        TaskSpecific.Origin.PLAN_AUTHORED,
        TaskSpecific.View.ORDERED_PLAN_STATE,
        authored,
        planAssertions);
    var required =
        policy instanceof AcceptancePolicy.RequireAll requireAll
            ? requireAll.requirements().stream()
                .filter(AcceptancePolicy.Requirement.TerminalAssertions.class::isInstance)
                .map(AcceptancePolicy.Requirement.TerminalAssertions.class::cast)
                .flatMap(requirement -> requirement.assertions().stream())
                .toList()
            : List.<AssertionStep>of();
    var hostView =
        request.persistence() instanceof WorkbookPlan.WorkbookPersistence.None
            ? strategy
                    .map(WorkbookExecutionEvidence.ExecutionStrategy::backend)
                    .filter(WorkbookExecutionEvidence.Backend.STREAMING_WRITE::equals)
                    .isPresent()
                ? TaskSpecific.View.COMPLETED_SCRATCH_WORKBOOK
                : TaskSpecific.View.COMPLETED_IN_MEMORY
            : TaskSpecific.View.VERIFIED_STAGED_WORKBOOK;
    addAssertions(evidence, TaskSpecific.Origin.HOST_REQUIRED, hostView, required, hostAssertions);
    if (evidence.isEmpty()) return new TaskSpecific.NotRequested();
    if (evidence.stream().anyMatch(a -> a.result() instanceof AssertionResult.Failed))
      return new TaskSpecific.Failed(evidence);
    if (evidence.stream().anyMatch(a -> a.result() instanceof AssertionResult.NotRun))
      return new TaskSpecific.Incomplete(evidence);
    return new TaskSpecific.Established(evidence);
  }

  @SuppressWarnings(
      "PMD.AvoidInstantiatingObjectsInLoops") // Each occurrence has distinct result evidence.
  private static void addAssertions(
      List<TaskSpecific.Assertion> evidence,
      TaskSpecific.Origin origin,
      TaskSpecific.View view,
      List<AssertionStep> declared,
      List<AssertionResult> observed) {
    int resultIndex = 0;
    for (int index = 0; index < declared.size(); index++) {
      AssertionStep step = declared.get(index);
      AssertionResult result;
      if (resultIndex < observed.size()
          && step.stepId().equals(observed.get(resultIndex).stepId())) {
        result = observed.get(resultIndex);
        resultIndex++;
      } else {
        result = new AssertionResult.NotRun(step.stepId(), step.assertion().assertionType());
      }
      evidence.add(new TaskSpecific.Assertion(origin, index, view, result));
    }
    for (int index = resultIndex; index < observed.size(); index++) {
      evidence.add(
          new TaskSpecific.Assertion(
              origin, declared.size() + index - resultIndex, view, observed.get(index)));
    }
  }

  private static List<WorkbookExecutionEvidence.Preservation> preservationOrNotRequested(
      List<WorkbookExecutionEvidence.Preservation> preservation) {
    List<WorkbookExecutionEvidence.Preservation> copied =
        List.copyOf(Objects.requireNonNull(preservation, "preservation must not be null"));
    return copied.isEmpty()
        ? List.of(new WorkbookExecutionEvidence.Preservation.NotRequested())
        : copied;
  }
}
