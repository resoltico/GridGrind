package dev.erst.gridgrind.engine.backend.xssf;

import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** Signals that the supplied encrypted-workbook password was incorrect. */
public final class InvalidWorkbookPasswordException extends IllegalArgumentException {
  private static final long serialVersionUID = 1L;
  private final @Nullable String trailingLineBreakReferenceId;

  /** Creates one semantic password failure without exposing private materialization paths. */
  public InvalidWorkbookPasswordException() {
    this(Optional.empty());
  }

  /** Keeps the reference identifier when the resolved password had a trailing line break. */
  public InvalidWorkbookPasswordException(Optional<String> trailingLineBreakReferenceId) {
    super("The supplied password did not unlock the source workbook");
    this.trailingLineBreakReferenceId = trailingLineBreakReferenceId.orElse(null);
  }

  /** Returns the safe identifier for the line-break diagnostic, when present. */
  public Optional<String> trailingLineBreakReferenceId() {
    return Optional.ofNullable(trailingLineBreakReferenceId);
  }
}
