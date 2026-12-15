package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;

/** Another GridGrind writer holds the destination publication lock. */
final class DestinationWriterBusyException extends IOException {
  private static final long serialVersionUID = 1L;

  DestinationWriterBusyException(String destination, Throwable cause) {
    super("workbook destination is busy: " + destination, cause);
  }

  DestinationWriterBusyException(String destination) {
    super("workbook destination is busy: " + destination);
  }
}
