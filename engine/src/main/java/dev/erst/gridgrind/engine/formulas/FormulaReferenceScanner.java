package dev.erst.gridgrind.engine.formulas;

import dev.erst.gridgrind.core.vocabulary.ProtocolDefinedNameValidation;
import java.util.Set;
import java.util.function.IntConsumer;
import java.util.function.IntPredicate;
import org.jspecify.annotations.Nullable;

/** Lexes formula hazards outside strings, quoted sheet qualifiers and bracket contents. */
public final class FormulaReferenceScanner {
  private FormulaReferenceScanner() {}

  /** References whose impact requires special handling before an edit. */
  public enum Hazard {
    NONE,
    TABLE,
    DYNAMIC,
    NAME,
    REFERENCE_ERROR
  }

  /** Checks an unparsed expression for a possible local name operand outside quoted text. */
  public static boolean mentionsName(String formula, String name) {
    return scan(formula, _ -> false, _ -> false, referenceKey(name), false) == Hazard.NAME;
  }

  /** Finds an explicit table reference or runtime-dependent function call. */
  public static Hazard firstHazard(String formula, Set<String> tableNames, boolean detectDynamic) {
    return scan(
        formula,
        tableStart(formula, tableNames),
        opening -> detectDynamic && !dynamicFunction(formula, opening).isEmpty(),
        null,
        false);
  }

  /** Checks for an actual reference error literal outside quoted text and identifiers. */
  public static boolean hasReferenceError(String formula) {
    return scan(formula, _ -> false, _ -> false, null, true) == Hazard.REFERENCE_ERROR;
  }

  /** Checks for a table-qualified structured reference outside quoted text. */
  public static boolean hasStructuredReference(String formula) {
    return scan(
            formula,
            end -> formula.charAt(end) == '[' && identifierStart(formula, end) < end,
            _ -> false,
            null,
            false)
        == Hazard.TABLE;
  }

  /** Finds a structured reference or dynamic call that could use the selected source. */
  public static Hazard sourceRemovalHazard(String formula, Set<String> tableNames, String source) {
    return scan(
        formula,
        tableStart(formula, tableNames),
        opening -> dynamicTargetMayUse(formula, opening, source, tableNames),
        null,
        false);
  }

  static void visitReferenceDelimiters(String formula, IntConsumer use) {
    scan(
        formula,
        index -> {
          use.accept(index);
          return false;
        },
        _ -> false,
        null,
        false);
  }

  private static IntPredicate tableStart(String formula, Set<String> names) {
    return end ->
        formula.charAt(end) == '['
            && !names.isEmpty()
            && names.contains(identifierBefore(formula, end));
  }

  private static boolean dynamicTargetMayUse(
      String formula, int opening, String source, Set<String> tableNames) {
    String function = dynamicFunction(formula, opening);
    if (function.isEmpty()) return false;
    String target = literalFirstArgument(formula, opening + 1);
    if (target == null) return true;
    if ("hyperlink".equals(function) && !target.startsWith("#")) return false;
    return mentionsName(target, source) || firstHazard(target, tableNames, false) == Hazard.TABLE;
  }

  private static @Nullable String literalFirstArgument(String formula, int start) {
    int opening = skipWhitespace(formula, start);
    if (opening >= formula.length() || formula.charAt(opening) != '"') return null;
    int closing = formula.indexOf('"', opening + 1);
    while (closing >= 0 && closing + 1 < formula.length() && formula.charAt(closing + 1) == '"') {
      closing = formula.indexOf('"', closing + 2);
    }
    if (closing < 0) return null;
    int end = skipWhitespace(formula, closing + 1);
    if (end == formula.length()) return null;
    return switch (formula.charAt(end)) {
      case ',', ')' -> formula.substring(opening + 1, closing).replace("\"\"", "\"").strip();
      default -> null;
    };
  }

  private static int skipWhitespace(String formula, int start) {
    int index = start;
    while (index < formula.length() && Character.isWhitespace(formula.charAt(index))) index++;
    return index;
  }

  private static Hazard scan(
      String formula,
      IntPredicate tableHazard,
      IntPredicate dynamicHazard,
      @Nullable String uncertainName,
      boolean detectError) {
    char quote = 0;
    int brackets = 0;
    int index = 0;
    while (index < formula.length()) {
      char symbol = formula.charAt(index);
      index++;
      if (quote != 0) {
        if (symbol == quote) quote = 0;
      } else if (brackets > 0) {
        switch (symbol) {
          case '[' -> brackets++;
          case ']' -> brackets--;
          case '\'' -> index++; // Structured references escape special characters with apostrophes.
          default -> {}
        }
      } else if (symbol == '"' || symbol == '\'') {
        quote = symbol;
      } else if (detectError && isReferenceError(formula, index, symbol)) {
        return Hazard.REFERENCE_ERROR;
      } else if (symbol == '[' || symbol == '!') {
        if (tableHazard.test(index - 1)) return Hazard.TABLE;
        if (symbol == '[') brackets++;
      } else if (symbol == '(' && dynamicHazard.test(index - 1)) {
        return Hazard.DYNAMIC;
      } else if (uncertainName != null
          && isOperandEnd(formula, index - 1, symbol)
          && uncertainName.equals(identifierBefore(formula, index - 1))) {
        return Hazard.NAME;
      }
    }
    return quote == 0
            && brackets == 0
            && uncertainName != null
            && uncertainName.equals(identifierBefore(formula, formula.length()))
        ? Hazard.NAME
        : Hazard.NONE;
  }

  private static boolean isReferenceError(String formula, int index, char symbol) {
    return symbol == '#' && formula.regionMatches(true, index, "REF!", 0, 4);
  }

  private static boolean isOperandEnd(String formula, int index, char symbol) {
    if (symbol == '!' || Character.isSurrogate(symbol) || isFormulaNamePart(symbol)) return false;
    int next = index;
    while (next < formula.length() && Character.isWhitespace(formula.charAt(next))) next++;
    return next == formula.length() || (formula.charAt(next) != '!' && formula.charAt(next) != '[');
  }

  private static String dynamicFunction(String formula, int parenthesis) {
    int end = parenthesis;
    while (end > 0 && Character.isWhitespace(formula.charAt(end - 1))) end--;
    String name = identifierBefore(formula, end);
    while (name.startsWith("_xlfn.") || name.startsWith("_xlws.")) name = name.substring(6);
    return ("indirect".equals(name) || "hyperlink".equals(name)) ? name : "";
  }

  private static String identifierBefore(String formula, int end) {
    return referenceKey(formula.substring(identifierStart(formula, end), end));
  }

  static int identifierStart(String formula, int end) {
    int start = end;
    while (start > 0) {
      int codePoint = formula.codePointBefore(start);
      if (!isFormulaNamePart(codePoint)) break;
      start -= Character.charCount(codePoint);
    }
    return start;
  }

  private static boolean isFormulaNamePart(int codePoint) {
    // Imported expressions can spell a stored name with decomposed combining marks.
    return ProtocolDefinedNameValidation.isIdentifierContinuation(codePoint)
        || switch (Character.getType(codePoint)) {
          case Character.NON_SPACING_MARK,
              Character.COMBINING_SPACING_MARK,
              Character.ENCLOSING_MARK ->
              true;
          default -> false;
        };
  }

  /** Folds a stored identifier for lexical comparison. */
  public static String referenceKey(String text) {
    return java.text.Normalizer.normalize(text, java.text.Normalizer.Form.NFC)
        .codePoints()
        .map(Character::toUpperCase)
        .map(Character::toLowerCase)
        .collect(StringBuilder::new, StringBuilder::appendCodePoint, StringBuilder::append)
        .toString();
  }
}
