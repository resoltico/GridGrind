package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.PreparedMutationStep;
import dev.erst.gridgrind.core.plan.ResolvedStep;
import dev.erst.gridgrind.core.plan.ResolvedTarget;
import dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.StepReference;
import dev.erst.gridgrind.engine.backend.streaming.StreamingWorkbookWriter;
import dev.erst.gridgrind.engine.backend.xssf.ResolvedMutationExecutor;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import java.io.IOException;
import java.util.Objects;

/**
 * Resolves one mutation, validates normal formulas in workbook state, then records their origin.
 */
final class FormulaAwareMutationStepExecutor {
  private final SemanticSelectorResolver selectorResolver;
  private final ExecutionInputBindings bindings;

  FormulaAwareMutationStepExecutor(
      SemanticSelectorResolver selectorResolver, ExecutionInputBindings bindings) {
    this.selectorResolver =
        Objects.requireNonNull(selectorResolver, "selectorResolver must not be null");
    this.bindings = Objects.requireNonNull(bindings, "bindings must not be null");
  }

  void execute(
      XssfWorkbook workbook,
      PreparedMutationStep prepared,
      FormulaOriginTracker formulaOrigins,
      StepReference authoringStep,
      ExecutionJournalRecorder.StepHandle journal)
      throws IOException {
    MutationStep mutationStep = prepared.authoredStep();
    ResolvedStep step =
        new ResolvedStep(
            (ResolvedTarget)
                selectorResolver.resolveMutationTarget(
                    workbook, prepared.target(), mutationStep.action()),
            MutationSecrets.finish(prepared.action(), bindings));
    FormulaOriginTracker.FormulaWrites writes = formulaOrigins.plannedWrites(workbook, step);
    var resolved = ResolvedMutationExecutor.apply(workbook, step);
    journal.bind((dev.erst.gridgrind.core.plan.Selector) resolved);
    formulaOrigins.record(workbook, writes, authoringStep);
  }

  void executeStreaming(
      StreamingWorkbookWriter writer,
      PreparedMutationStep prepared,
      ExecutionJournalRecorder.StepHandle journal)
      throws IOException {
    var target =
        writer.apply(
            new ResolvedStep(
                (ResolvedTarget) prepared.target(),
                MutationSecrets.finish(prepared.action(), bindings)));
    journal.bind(target);
  }
}
