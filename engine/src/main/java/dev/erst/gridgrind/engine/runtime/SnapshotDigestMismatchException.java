package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;

/** Refuses an execution whose approved byte identity could not be established. */
final class SnapshotDigestMismatchException extends IOException {
  private static final long serialVersionUID = 1L;

  SnapshotDigestMismatchException(String message) {
    super("The retained input does not match the host snapshot SHA-256 for " + message + ".");
  }
}
