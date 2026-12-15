package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;

/** A final rename primitive refused the change before committing it. */
final class DestinationPublicationRefusedException extends IOException {
  private static final long serialVersionUID = 1L;
  private final boolean collision;

  DestinationPublicationRefusedException(String message, boolean collision, Throwable cause) {
    super(message, cause);
    this.collision = collision;
  }

  boolean collision() {
    return collision;
  }
}
