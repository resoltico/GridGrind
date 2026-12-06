package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.problem.ProblemContext;
import org.jspecify.annotations.Nullable;

/** Signals that a plan effect exceeds the authority supplied by the trusted execution host. */
final class ExecutionAuthorityDeniedException extends IllegalArgumentException {
  private static final long serialVersionUID = 1L;

  private final transient ProblemContext.@Nullable ValidateStep stepContext;

  ExecutionAuthorityDeniedException(String message) {
    this(message, null);
  }

  ExecutionAuthorityDeniedException(
      String message, ProblemContext.@Nullable ValidateStep stepContext) {
    super(message);
    this.stepContext = stepContext;
  }

  ProblemContext contextOr(ProblemContext fallback) {
    return stepContext == null ? fallback : stepContext;
  }
}
