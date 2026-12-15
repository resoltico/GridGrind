package dev.erst.gridgrind.core.problem;

import java.util.Optional;

/** Safe authority-intake wording, distinct from a valid grant denying an action. */
public enum AuthorityDocumentIssue {
  SYNTAX("Authority document is not valid JSON."),
  SHAPE("Authority document does not match the declared grant structure."),
  DOCUMENT_TOO_LARGE("Authority document exceeds the supported byte limit."),
  VALUE("Authority document contains a value that violates a declared grant constraint.");

  private final String message;

  AuthorityDocumentIssue(String message) {
    this.message = message;
  }

  /** Returns safe wording without echoing document values or provider exception text. */
  public String message() {
    return message;
  }

  /** Adds the expected shape supplied by the document format owner. */
  String messageFor(Optional<String> expectedShape) {
    return this == SHAPE
        ? expectedShape.map(shape -> "%s Expected %s.".formatted(message, shape)).orElse(message)
        : message;
  }
}
