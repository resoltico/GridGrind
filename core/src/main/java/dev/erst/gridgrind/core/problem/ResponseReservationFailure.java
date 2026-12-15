package dev.erst.gridgrind.core.problem;

/** Problems that can prevent reservation of a new primary response file. */
public enum ResponseReservationFailure {
  EXISTS(
      "The response file already exists at %s.",
      "Choose a new --response path or remove the existing file."),
  DIRECTORY(
      "The response path %s is a directory.",
      "Choose a new filename inside a writable directory for --response."),
  UNWRITABLE(
      "The response file could not be created at %s.",
      "Choose a writable --response path whose parent directory already exists.");

  private final String message;
  private final String resolution;

  ResponseReservationFailure(String message, String resolution) {
    this.message = message;
    this.resolution = resolution;
  }

  /** Describes the specific reservation refusal at the requested destination. */
  public String message(String path) {
    return message.formatted(path);
  }

  /** Returns the correction for this refusal. */
  public String resolution() {
    return resolution;
  }
}
