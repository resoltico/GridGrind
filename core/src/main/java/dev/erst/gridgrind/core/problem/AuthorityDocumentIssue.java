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

  /** Explains the expected entry shape for a reliably located secret-reference refusal. */
  public String messageFor(Optional<String> jsonPath) {
    if (this == SHAPE
        && jsonPath.isPresent()
        && jsonPath.orElseThrow().startsWith("allowedSecretReferences[")) {
      return "Authority document does not match the declared grant structure."
          + " allowedSecretReferences entries must be objects with an id field,"
          + " for example {\"id\":\"secret-id\"}.";
    }
    return message;
  }
}
