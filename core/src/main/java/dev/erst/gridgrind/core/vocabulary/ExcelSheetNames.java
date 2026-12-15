package dev.erst.gridgrind.core.vocabulary;

import dev.erst.gridgrind.core.limits.Limit;
import dev.erst.gridgrind.core.problem.MessageInvariant;
import dev.erst.gridgrind.core.problem.ValueInvariantException;
import java.util.Objects;
import java.util.Optional;

/** Shared Excel sheet-name validation rules reused across protocol and engine surfaces. */
@dev.erst.gridgrind.core.limits.EnforcesLimit({
  dev.erst.gridgrind.core.limits.Limit.ID_SHEET_NAME_CONTRACT
})
public final class ExcelSheetNames {
  private static final String INVALID_EXCEL_SHEET_CHARACTERS = ":\\/?*[]";

  private ExcelSheetNames() {}

  /** Validates the spelling of a sheet reference. */
  public static void requireValid(String value, String fieldName) {
    Objects.requireNonNull(value, fieldName + " must not be null");
    violation(value)
        .ifPresent(violation -> {
          throw invalid(violation, fieldName);
        });
  }

  /** Validates a name for a sheet that will be created or renamed. */
  public static void requireCreatable(String value, String fieldName) {
    requireValid(value, fieldName);
    if ("History".equalsIgnoreCase(value)) {
      throw invalid(ExcelSheetNameProblem.reservedHistory(), fieldName);
    }
  }

  /** Returns the first sheet-reference spelling violation, if any. */
  public static Optional<ExcelSheetNameProblem> violation(String value) {
    Objects.requireNonNull(value, "value must not be null");
    if (value.isBlank()) {
      return Optional.of(ExcelSheetNameProblem.blank());
    }
    if (value.length() > Limit.MAX_SHEET_NAME_LENGTH) {
      return Optional.of(ExcelSheetNameProblem.tooLong(value));
    }
    if (value.charAt(0) == '\'' || value.charAt(value.length() - 1) == '\'') {
      return Optional.of(ExcelSheetNameProblem.boundaryQuote(value));
    }
    for (int index = 0; index < value.length(); index++) {
      char current = value.charAt(index);
      if (isInvalidExcelSheetCharacter(current)) {
        return Optional.of(
            ExcelSheetNameProblem.invalidCharacter(displayCharacter(current), index + 1, value));
      }
    }
    return Optional.empty();
  }

  private static ValueInvariantException invalid(ExcelSheetNameProblem problem, String fieldName) {
    return new ValueInvariantException(
        new MessageInvariant(problem.message(fieldName), Optional.of(fieldName)));
  }

  private static boolean isInvalidExcelSheetCharacter(char value) {
    return value == 0x0000 || value == 0x0003 || INVALID_EXCEL_SHEET_CHARACTERS.indexOf(value) >= 0;
  }

  private static String displayCharacter(char value) {
    if (Character.isISOControl(value)) {
      return "U+%04X".formatted((int) value);
    }
    return "'" + value + "'";
  }
}
