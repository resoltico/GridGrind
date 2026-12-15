package dev.erst.gridgrind.core.source;

/** Identifies and explains a line break at the end of a resolved secret. */
public final class SecretLineEnding {
  private SecretLineEnding() {}

  /** Reports whether one final character is a carriage return or line feed. */
  public static boolean isLineBreak(char lastCharacter) {
    return lastCharacter == '\r' || lastCharacter == '\n';
  }

  /** Describes the condition using only the safe reference identifier. */
  public static String message(String referenceId) {
    return "Secret \"%s\" ends with a line break. GridGrind uses the resolved value exactly."
        .formatted(referenceId);
  }
}
