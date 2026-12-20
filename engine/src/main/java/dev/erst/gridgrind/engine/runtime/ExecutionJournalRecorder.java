package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.plan.WorkbookStep;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.result.ExecutionJournal;
import dev.erst.gridgrind.core.result.ExecutionJournalLevel;
import dev.erst.gridgrind.core.result.ExecutionProgressEvent;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.nio.file.Path;
import java.time.Instant;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** Captures one structured execution journal while optionally streaming verbose progress. */
final class ExecutionJournalRecorder {
  private final ExecutionJournalLevel level;
  private final ExecutionJournal.SourceSummary source;
  private final ExecutionProgressSink sink;
  private boolean sinkFailed;
  private boolean planCompleted;
  private final long planStartNanos;
  private final List<ExecutionJournal.Step> steps = new ArrayList<>();
  private ExecutionJournal.Phase validation = ExecutionJournal.Phase.notStarted();
  private ExecutionJournal.Phase authority = ExecutionJournal.Phase.notStarted();
  private ExecutionJournal.Phase inputResolution = ExecutionJournal.Phase.notStarted();
  private ExecutionJournal.Phase open = ExecutionJournal.Phase.notStarted();
  private ExecutionJournal.Calculation calculation =
      new ExecutionJournal.Calculation(
          ExecutionJournal.Phase.notStarted(), ExecutionJournal.Phase.notStarted());
  private ExecutionJournal.Phase persistencePhase = ExecutionJournal.Phase.notStarted();
  private ExecutionJournal.Phase close = ExecutionJournal.Phase.notStarted();

  private ExecutionJournalRecorder(
      ExecutionJournalLevel level,
      ExecutionJournal.SourceSummary source,
      ExecutionProgressSink sink) {
    this.level = level;
    this.source = source;
    this.sink = sink;
    this.planStartNanos = System.nanoTime();
    emit(
        ExecutionProgressEvent.Category.PLAN,
        ExecutionProgressEvent.Status.STARTED,
        null,
        null,
        null);
  }

  static ExecutionJournalRecorder start(
      WorkbookPlan request, ExecutionProgressSink sink, Path workingDirectory) {
    ExecutionProgressSink liveSink = ExecutionProgressSink.requireNonNull(sink);
    ExecutionJournalLevel level =
        request == null ? ExecutionJournalLevel.SUMMARY : request.journalLevel();
    ExecutionJournal.SourceSummary source =
        request == null
            ? new ExecutionJournal.SourceSummary(Optional.empty(), Optional.empty())
            : new ExecutionJournal.SourceSummary(
                Optional.of(ExecutionRequestPaths.reqSourceType(request)),
                Optional.ofNullable(
                    ExecutionRequestPaths.reqSourcePath(request, workingDirectory)));
    return new ExecutionJournalRecorder(level, source, liveSink);
  }

  PhaseHandle beginValidation() {
    return new PhaseHandle(
        ExecutionProgressEvent.Category.VALIDATION, null, null, phase -> validation = phase);
  }

  PhaseHandle beginAuthority() {
    return new PhaseHandle(
        ExecutionProgressEvent.Category.AUTHORITY, null, null, phase -> authority = phase);
  }

  PhaseHandle beginOpen() {
    return new PhaseHandle(ExecutionProgressEvent.Category.OPEN, null, null, phase -> open = phase);
  }

  PhaseHandle beginInputResolution() {
    return new PhaseHandle(
        ExecutionProgressEvent.Category.RESOLVE_INPUTS,
        null,
        null,
        phase -> inputResolution = phase);
  }

  PhaseHandle beginPersistence() {
    return new PhaseHandle(
        ExecutionProgressEvent.Category.PERSIST, null, null, phase -> persistencePhase = phase);
  }

  PhaseHandle beginClose() {
    return new PhaseHandle(
        ExecutionProgressEvent.Category.CLOSE, null, null, phase -> close = phase);
  }

  PhaseHandle beginCalculationPreflight() {
    return new PhaseHandle(
        ExecutionProgressEvent.Category.CALCULATION_PREFLIGHT,
        null,
        null,
        phase -> calculation = new ExecutionJournal.Calculation(phase, calculation.execution()));
  }

  PhaseHandle beginCalculationExecution() {
    return new PhaseHandle(
        ExecutionProgressEvent.Category.CALCULATION_EXECUTION,
        null,
        null,
        phase -> calculation = new ExecutionJournal.Calculation(calculation.preflight(), phase));
  }

  void markCalculationPreflightNotRequested() {
    calculation =
        new ExecutionJournal.Calculation(
            ExecutionJournal.Phase.notRequested(), calculation.execution());
  }

  void markCalculationExecutionNotRequested() {
    calculation =
        new ExecutionJournal.Calculation(
            calculation.preflight(), ExecutionJournal.Phase.notRequested());
  }

  StepHandle beginStep(int stepIndex, WorkbookStep step) {
    return new StepHandle(stepIndex, step);
  }

  ExecutionJournal buildSuccess(int plannedStepCount) {
    return buildSuccess(plannedStepCount, false);
  }

  ExecutionJournal buildSuccess(int plannedStepCount, boolean emitPlanOutcomeEvent) {
    if (emitPlanOutcomeEvent) {
      emit(
          ExecutionProgressEvent.Category.PLAN,
          ExecutionProgressEvent.Status.SUCCEEDED,
          null,
          null,
          null);
    }
    return new ExecutionJournal(
        level,
        source,
        validation,
        authority,
        inputResolution,
        open,
        calculation,
        persistencePhase,
        close,
        journalSteps(),
        ExecutionJournal.Outcome.succeeded(
            plannedStepCount, completedStepCount(), outcomeDurationMillis()));
  }

  ExecutionJournal buildFailure(
      int plannedStepCount,
      GridGrindProblemCode failureCode,
      @Nullable Integer failedStepIndex,
      @Nullable StepId failedStepId) {
    return buildFailure(plannedStepCount, failureCode, failedStepIndex, failedStepId, false);
  }

  ExecutionJournal buildFailure(
      int plannedStepCount,
      GridGrindProblemCode failureCode,
      @Nullable Integer failedStepIndex,
      @Nullable StepId failedStepId,
      boolean emitPlanOutcomeEvent) {
    if (emitPlanOutcomeEvent) {
      emit(
          ExecutionProgressEvent.Category.PLAN,
          ExecutionProgressEvent.Status.FAILED,
          failureCode,
          failedStepIndex,
          failedStepId);
    }
    return new ExecutionJournal(
        level,
        source,
        validation,
        authority,
        inputResolution,
        open,
        calculation,
        persistencePhase,
        close,
        journalSteps(),
        ExecutionJournal.Outcome.failed(
            plannedStepCount,
            completedStepCount(),
            outcomeDurationMillis(),
            Objects.requireNonNull(failureCode, "failureCode must not be null"),
            failedStepIndex == null || failedStepId == null
                ? Optional.empty()
                : Optional.of(new ExecutionJournal.FailureStep(failedStepIndex, failedStepId))));
  }

  ExecutionJournal completeResourceFailure(int plannedStepCount) {
    var code = GridGrindProblemCode.HEAP_EXHAUSTED;
    planCompleted = true;
    emit(
        ExecutionProgressEvent.Category.PLAN,
        ExecutionProgressEvent.Status.FAILED,
        code,
        null,
        null);
    return new ExecutionJournal(
        ExecutionJournalLevel.SUMMARY,
        source,
        phaseWithoutTiming(validation),
        phaseWithoutTiming(authority),
        phaseWithoutTiming(inputResolution),
        phaseWithoutTiming(open),
        new ExecutionJournal.Calculation(
            phaseWithoutTiming(calculation.preflight()),
            phaseWithoutTiming(calculation.execution())),
        phaseWithoutTiming(persistencePhase),
        phaseWithoutTiming(close),
        List.of(),
        ExecutionJournal.Outcome.failed(
            plannedStepCount, completedStepCount(), Optional.empty(), code, Optional.empty()));
  }

  private List<ExecutionJournal.Step> journalSteps() {
    return switch (level) {
      case SUMMARY ->
          steps.stream()
              .map(step ->
                  new ExecutionJournal.Step(
                      step.stepIndex(),
                      step.stepId(),
                      step.stepKind(),
                      step.stepType(),
                      step.resolvedTargets(),
                      phaseWithoutTiming(step.phase()),
                      step.outcome(),
                      step.failure()))
              .toList();
      case NORMAL, VERBOSE -> List.copyOf(steps);
    };
  }

  static ExecutionJournal.Phase phaseWithoutTiming(ExecutionJournal.Phase phase) {
    return switch (phase) {
      case ExecutionJournal.Phase.NotStarted notStarted -> notStarted;
      case ExecutionJournal.Phase.NotRequested notRequested -> notRequested;
      case ExecutionJournal.Phase.Succeeded _ -> ExecutionJournal.Phase.succeededWithoutTiming();
      case ExecutionJournal.Phase.Failed _ -> ExecutionJournal.Phase.failedWithoutTiming();
    };
  }

  private int completedStepCount() {
    return (int)
        steps.stream()
            .filter(step -> step.outcome() == ExecutionJournal.StepOutcome.SUCCEEDED)
            .count();
  }

  dev.erst.gridgrind.core.result.ExecutionJournal completePlan(
      dev.erst.gridgrind.core.result.WorkbookResult result, int count) {
    if (planCompleted) throw new IllegalStateException("Plan outcome is already complete");
    planCompleted = true;
    return switch (result) {
      case dev.erst.gridgrind.core.result.WorkbookResult.Success _ -> buildSuccess(count, true);
      case dev.erst.gridgrind.core.result.WorkbookResult.Failure failure -> {
        var failedStep =
            failure.journal().outcome() instanceof ExecutionJournal.Outcome.Failed outcome
                ? outcome.failedStep()
                : Optional.<ExecutionJournal.FailureStep>empty();
        yield buildFailure(
            count,
            failure.problem().code(),
            failedStep.map(ExecutionJournal.FailureStep::failedStepIndex).orElse(null),
            failedStep.map(ExecutionJournal.FailureStep::failedStepId).orElse(null),
            true);
      }
    };
  }

  private void emit(
      ExecutionProgressEvent.Category category,
      ExecutionProgressEvent.Status status,
      @Nullable GridGrindProblemCode problemCode,
      @Nullable Integer stepIndex,
      @Nullable StepId stepId) {
    if (level != ExecutionJournalLevel.VERBOSE || sinkFailed) {
      return;
    }
    String timestamp = Instant.now().toString();
    Optional<Integer> optionalStepIndex = Optional.ofNullable(stepIndex);
    Optional<StepId> optionalStepId = Optional.ofNullable(stepId);
    try {
      sink.emit(
          switch (status) {
            case STARTED ->
                ExecutionProgressEvent.started(
                    timestamp, category, optionalStepIndex, optionalStepId);
            case SUCCEEDED ->
                ExecutionProgressEvent.succeeded(
                    timestamp, category, optionalStepIndex, optionalStepId);
            case FAILED ->
                ExecutionProgressEvent.failed(
                    timestamp,
                    category,
                    Objects.requireNonNull(problemCode, "problemCode must not be null"),
                    optionalStepIndex,
                    optionalStepId);
          });
    } catch (RuntimeException failure) {
      sinkFailed = true;
    }
  }

  List<dev.erst.gridgrind.core.problem.RequestWarning> diagnostics() {
    return sinkFailed
        ? List.of(dev.erst.gridgrind.core.problem.RequestWarning.progressSinkFailed())
        : List.of();
  }

  private static long elapsedMillis(long startedAtNanos) {
    return (System.nanoTime() - startedAtNanos) / 1_000_000L;
  }

  private boolean recordsTiming() {
    return level != ExecutionJournalLevel.SUMMARY;
  }

  private Optional<Long> outcomeDurationMillis() {
    return recordsTiming() ? Optional.of(elapsedMillis(planStartNanos)) : Optional.empty();
  }

  /** Mutable handle that completes one top-level or nested execution phase exactly once. */
  final class PhaseHandle {
    private final ExecutionProgressEvent.Category category;
    private final @Nullable Integer stepIndex;
    private final @Nullable StepId stepId;
    private final java.util.function.Consumer<ExecutionJournal.Phase> consumer;
    private final @Nullable String startedAt;
    private final long startedAtNanos;
    private boolean finished;

    private PhaseHandle(
        ExecutionProgressEvent.Category category,
        @Nullable Integer stepIndex,
        @Nullable StepId stepId,
        java.util.function.Consumer<ExecutionJournal.Phase> consumer) {
      this.category = category;
      this.stepIndex = stepIndex;
      this.stepId = stepId;
      this.consumer = consumer;
      this.startedAt = recordsTiming() ? Instant.now().toString() : null;
      this.startedAtNanos = recordsTiming() ? System.nanoTime() : 0L;
      emit(category, ExecutionProgressEvent.Status.STARTED, null, stepIndex, stepId);
    }

    ExecutionJournal.Phase succeed() {
      return finish(ExecutionProgressEvent.Status.SUCCEEDED, null);
    }

    ExecutionJournal.Phase fail(GridGrindProblemCode problemCode) {
      return finish(
          ExecutionProgressEvent.Status.FAILED,
          Objects.requireNonNull(problemCode, "problemCode must not be null"));
    }

    private ExecutionJournal.Phase finish(
        ExecutionProgressEvent.Status status, @Nullable GridGrindProblemCode problemCode) {
      if (finished) {
        throw new IllegalStateException("phase already finished: " + category);
      }
      finished = true;
      ExecutionJournal.Phase phase =
          finishedPhase(status == ExecutionProgressEvent.Status.SUCCEEDED);
      consumer.accept(phase);
      emit(category, status, problemCode, stepIndex, stepId);
      return phase;
    }

    private ExecutionJournal.Phase finishedPhase(boolean succeeded) {
      if (!recordsTiming()) {
        return succeeded
            ? ExecutionJournal.Phase.succeededWithoutTiming()
            : ExecutionJournal.Phase.failedWithoutTiming();
      }
      String phaseStartedAt = Objects.requireNonNull(startedAt, "startedAt must not be null");
      String finishedAt = Instant.now().toString();
      long durationMillis = elapsedMillis(startedAtNanos);
      return succeeded
          ? ExecutionJournal.Phase.succeeded(phaseStartedAt, finishedAt, durationMillis)
          : ExecutionJournal.Phase.failed(phaseStartedAt, finishedAt, durationMillis);
    }
  }

  /** Mutable handle that collects timing, outcome, and calculation telemetry for one step. */
  final class StepHandle {
    private final int stepIndex;
    private final WorkbookStep step;
    private final PhaseHandle phaseHandle;
    private List<ExecutionJournal.Target> targets = List.of();

    private StepHandle(int stepIndex, WorkbookStep step) {
      this.stepIndex = stepIndex;
      this.step = step;
      this.phaseHandle =
          new PhaseHandle(
              ExecutionProgressEvent.Category.STEP, stepIndex, step.stepId(), phase -> {});
    }

    dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces.StepReference reference() {
      return ExecutionStepContextFactory.referenceFor(stepIndex, step);
    }

    void bind(dev.erst.gridgrind.core.plan.Selector target) {
      targets = ExecutionJournalTargetResolver.resolve(target, level);
    }

    void observe(
        dev.erst.gridgrind.core.plan.Selector target,
        dev.erst.gridgrind.core.plan.InspectionResult result) {
      targets =
          ObservedJournalTargets.from(target, result)
              .orElseGet(() -> ExecutionJournalTargetResolver.resolve(target, level));
    }

    void observeAssertion(
        dev.erst.gridgrind.core.plan.Selector target,
        List<dev.erst.gridgrind.core.plan.InspectionResult> observations) {
      if (!observations.isEmpty()) observe(target, observations.getFirst());
    }

    void succeed() {
      ExecutionJournal.Phase phase = phaseHandle.succeed();
      steps.add(
          new ExecutionJournal.Step(
              stepIndex,
              step.stepId(),
              step.stepKind(),
              ExecutionStepKinds.stepType(step),
              targets,
              phase,
              ExecutionJournal.StepOutcome.SUCCEEDED,
              Optional.empty()));
    }

    void fail(
        GridGrindProblemCode code,
        dev.erst.gridgrind.core.problem.GridGrindProblemCategory category,
        String stage,
        String message) {
      ExecutionJournal.Phase phase = phaseHandle.fail(code);
      steps.add(
          new ExecutionJournal.Step(
              stepIndex,
              step.stepId(),
              step.stepKind(),
              ExecutionStepKinds.stepType(step),
              targets,
              phase,
              ExecutionJournal.StepOutcome.FAILED,
              Optional.of(
                  new ExecutionJournal.FailureClassification(code, category, stage, message))));
    }
  }
}
