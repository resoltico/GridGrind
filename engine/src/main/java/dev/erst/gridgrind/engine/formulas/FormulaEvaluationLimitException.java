package dev.erst.gridgrind.engine.formulas;

/** Signals that native formula evaluation exhausted the call stack. */
public final class FormulaEvaluationLimitException extends RuntimeException {
  private static final long serialVersionUID = 1L;

  /** Retains the native failure without exposing formula text. */
  public FormulaEvaluationLimitException(StackOverflowError cause) {
    super("Formula evaluation exceeded the call stack", cause);
  }
}
