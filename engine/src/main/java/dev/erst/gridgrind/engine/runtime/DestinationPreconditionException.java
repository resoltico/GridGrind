package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;

/** Refuses an execution whose approved byte identity could not be established. */
final class DestinationPreconditionException extends IOException {
  private static final long serialVersionUID = 1L;

  DestinationPreconditionException(String message) {
    super(message);
  }

  DestinationPreconditionException(String message, IOException cause) {
    super(message, cause);
  }
}
