package dev.erst.gridgrind.core.model.formula;

import dev.erst.gridgrind.core.source.OoxmlTextValidation;
import java.util.Objects;

/** Canonical validation for normal and raw OOXML formula-body authoring contracts. */
public final class FormulaTextValidation {
  private FormulaTextValidation() {}

  /** Validates the parseable {@code FORMULA} body before it reaches the authoring path. */
  public static String requireNormalFormulaBody(String formula, String fieldName) {
    String normalized =
        requireNonBlank(
            formula, fieldName, message -> new InvalidFormulaInputException(message, fieldName));
    normalized = stripLeadingEquals(normalized, fieldName);
    if (normalized.isBlank())
      throw new InvalidFormulaInputException(fieldName + " must not be blank", fieldName);
    if (normalized.startsWith("{=") && normalized.endsWith("}")) {
      throw new InvalidFormulaInputException(
          fieldName + " must be scalar; use SET_ARRAY_FORMULA for an array formula", fieldName);
    }
    try {
      OoxmlTextValidation.requireXml10CharacterData(normalized, fieldName);
    } catch (IllegalArgumentException invalid) {
      var translated =
          new InvalidFormulaInputException(
              Objects.requireNonNull(invalid.getMessage(), "validation message must not be null"),
              fieldName);
      translated.initCause(invalid);
      throw translated;
    }
    FormulaInputSecurity.rejectDde(normalized);
    return normalized;
  }

  /** Validates a formula body after authored leading-equals normalization. */
  public static String requireCanonicalNormalFormulaBody(String formula, String fieldName) {
    if (formula.startsWith("="))
      throw new InvalidFormulaInputException(fieldName + " still begins with =", fieldName);
    return requireNormalFormulaBody(formula, fieldName);
  }

  /** Validates opaque {@code RAW_FORMULA} character data without interpreting formula syntax. */
  public static String requireRawFormulaBody(String formula, String fieldName) {
    String normalized =
        requireNonBlank(
            formula, fieldName, message -> new InvalidRawFormulaTextException(message, fieldName));
    normalized = stripLeadingEquals(normalized, fieldName);
    if (normalized.isBlank())
      throw new InvalidRawFormulaTextException(fieldName + " must not be blank", fieldName);
    try {
      requireXml10CharacterData(normalized);
    } catch (InvalidRawFormulaTextException invalid) {
      throw new InvalidRawFormulaTextException(invalid.publicMessage(), fieldName, invalid);
    }
    return normalized;
  }

  /** Validates opaque OOXML formula character data after input normalization. */
  public static String requireCanonicalRawFormulaBody(String formula, String fieldName) {
    if (formula.startsWith("="))
      throw new InvalidRawFormulaTextException(fieldName + " still begins with =", fieldName);
    return requireRawFormulaBody(formula, fieldName);
  }

  /** Rejects every Unicode code point that XML 1.0 forbids in character data. */
  public static void requireXml10CharacterData(String formula) {
    try {
      OoxmlTextValidation.requireXml10CharacterData(formula, "formula text");
    } catch (IllegalArgumentException exception) {
      throw new InvalidRawFormulaTextException(
          Objects.requireNonNull(exception.getMessage(), "validation message must not be null"),
          exception);
    }
  }

  private static String requireNonBlank(
      String formula,
      String fieldName,
      java.util.function.Function<String, ? extends IllegalArgumentException> failure) {
    Objects.requireNonNull(formula, fieldName + " must not be null");
    if (formula.isBlank()) {
      throw failure.apply(fieldName + " must not be blank");
    }
    return formula;
  }

  private static String stripLeadingEquals(String formula, String fieldName) {
    if (formula.startsWith("==")) {
      throw new InvalidFormulaInputException(
          fieldName + " must not begin with more than one =", fieldName);
    }
    return formula.startsWith("=") ? formula.substring(1) : formula;
  }
}
