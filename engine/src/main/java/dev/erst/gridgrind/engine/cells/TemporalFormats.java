package dev.erst.gridgrind.engine.cells;

import java.util.Locale;
import java.util.Optional;
import org.apache.poi.ss.usermodel.DateUtil;
import org.jspecify.annotations.Nullable;

/** Shared number-format heuristics for projected temporal readback metadata. */
public final class TemporalFormats {
  private static final java.util.regex.Pattern CONDITION =
      java.util.regex.Pattern.compile(
          "^(?:\\[(?:[A-Za-z]+|Color[0-9]+)\\])*\\[(<=|>=|<>|<|>|=)([+-]?(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[Ee][+-]?\\d+)?)\\]");

  private TemporalFormats() {}

  /** Selects the applicable numeric section before either formatting or temporal classification. */
  static ActiveSection activeSection(double number, String format) {
    var sections = splitSections(format);
    boolean conditional = false;
    for (int index = 0; index < Math.min(sections.size(), 3); index++) {
      String section = sections.get(index);
      var condition = CONDITION.matcher(section);
      if (condition.find()) {
        conditional = true;
        double threshold = Double.parseDouble(condition.group(2));
        if (conditionMatches(number, condition.group(1), threshold)) {
          return new ActiveSection(condition.replaceFirst(""), number);
        }
      } else if (conditional) {
        return new ActiveSection(section, number);
      }
    }
    if (conditional) return new ActiveSection("General", number);
    int index = number < 0 && sections.size() > 1 ? 1 : number == 0 && sections.size() > 2 ? 2 : 0;
    return new ActiveSection(sections.get(index), index == 1 ? Math.abs(number) : number);
  }

  private static java.util.List<String> splitSections(String format) {
    var sections = new java.util.ArrayList<String>(4);
    int start = 0;
    boolean quoted = false;
    boolean bracket = false;
    int index = 0;
    while (index < format.length()) {
      char symbol = format.charAt(index);
      index++;
      if (symbol == '"') quoted = !quoted;
      if (quoted) continue;
      switch (symbol) {
        case '\\', '_', '*' -> index++;
        case '[' -> bracket = true;
        case ']' -> bracket = false;
        case ';' -> {
          if (!bracket) {
            sections.add(format.substring(start, index - 1));
            start = index;
          }
        }
        default -> {}
      }
    }
    sections.add(format.substring(start));
    return sections;
  }

  private static boolean conditionMatches(double number, String operator, double threshold) {
    return switch (operator) {
      case "<" -> number < threshold;
      case "<=" -> number <= threshold;
      case ">" -> number > threshold;
      case ">=" -> number >= threshold;
      case "=" -> number == threshold;
      case "<>" -> number != threshold;
      default -> throw new IllegalStateException("Unknown number-format condition");
    };
  }

  record ActiveSection(String format, double displayNumber) {}

  static double civilDisplaySerial(
      ActiveSection section, dev.erst.gridgrind.core.model.value.ExcelDateSystem calendar) {
    double number = section.displayNumber();
    if (number >= calendar.maximumSerial() + 1
        || number < calendar.maximumSerial() + 1 - 0.5 / 86_400
        || normalizeFormat(section.format()).matches("(?s).*s\\.0+.*")) {
      return number;
    }
    return switch (observedKind(section.format()).orElse(null)) {
      case DATE, DATE_TIME -> calendar.maximumSerial() + 1 - 1.0 / 86_400;
      case null -> number;
      case TIME, ELAPSED -> number;
    };
  }

  /** Returns the temporal semantic implied by one Excel number format, when any. */
  public static Optional<dev.erst.gridgrind.core.model.value.CellTemporalKind> observedKind(
      String numberFormat) {
    String normalized = normalizeFormat(numberFormat);
    if (normalized.matches("(?s).*\\[(?:h{1,2}|m{1,2}|s{1,2})\\].*"))
      return Optional.of(dev.erst.gridgrind.core.model.value.CellTemporalKind.ELAPSED);
    if (!DateUtil.isADateFormat(-1, numberFormat)) {
      return Optional.empty();
    }
    boolean containsTimeFields = containsTimeFields(normalized);
    if (!containsTimeFields) {
      return Optional.of(dev.erst.gridgrind.core.model.value.CellTemporalKind.DATE);
    }
    return Optional.of(
        containsDateFields(normalized)
            ? dev.erst.gridgrind.core.model.value.CellTemporalKind.DATE_TIME
            : dev.erst.gridgrind.core.model.value.CellTemporalKind.TIME);
  }

  private static boolean containsTimeFields(String normalizedFormat) {
    return normalizedFormat.contains("am/pm")
        || normalizedFormat.contains("a/p")
        || normalizedFormat.contains(":")
        || normalizedFormat.contains("h")
        || normalizedFormat.contains("s");
  }

  private static boolean containsDateFields(String normalizedFormat) {
    return normalizedFormat.contains("y")
        || normalizedFormat.contains("d")
        || containsMonthDateToken(normalizedFormat);
  }

  private static boolean containsMonthDateToken(String normalizedFormat) {
    int cursor = 0;
    while (cursor < normalizedFormat.length()) {
      if (normalizedFormat.charAt(cursor) != 'm') {
        cursor++;
        continue;
      }
      int end = cursor + 1;
      while (end < normalizedFormat.length() && normalizedFormat.charAt(end) == 'm') {
        end++;
      }
      if (!isMinuteToken(normalizedFormat, cursor, end)) {
        return true;
      }
      cursor = end;
    }
    return false;
  }

  private static boolean isMinuteToken(
      String normalizedFormat, int startInclusive, int endExclusive) {
    char previous = previousSignificant(normalizedFormat, startInclusive - 1);
    char next = nextSignificant(normalizedFormat, endExclusive);
    return isTimeContext(previous) || isTimeContext(next);
  }

  private static boolean isTimeContext(char value) {
    return value == 'h' || value == 's' || value == ':';
  }

  private static char previousSignificant(String text, int cursor) {
    int current = cursor;
    while (current >= 0 && Character.isWhitespace(text.charAt(current))) {
      current--;
    }
    return current >= 0 ? text.charAt(current) : '\0';
  }

  private static char nextSignificant(String text, int cursor) {
    int current = cursor;
    while (current < text.length() && Character.isWhitespace(text.charAt(current))) {
      current++;
    }
    return current < text.length() ? text.charAt(current) : '\0';
  }

  private static String normalizeFormat(String numberFormat) {
    StringBuilder builder = new StringBuilder(numberFormat.length());
    boolean quoted = false;
    int cursor = 0;
    while (cursor < numberFormat.length()) {
      char current = lowercased(numberFormat, cursor);
      if (current == '"') {
        quoted = !quoted;
        cursor++;
        continue;
      }
      if (quoted) {
        cursor++;
        continue;
      }
      if (isEscapedCharacter(numberFormat, current, cursor)) {
        cursor += 2;
        continue;
      }
      BracketSection section = readBracketSection(numberFormat, cursor);
      if (section != null) {
        builder.append(section.text());
        cursor = section.nextIndex();
        continue;
      }
      builder.append(current);
      cursor++;
    }
    return builder.toString();
  }

  private static boolean isEscapedCharacter(String numberFormat, char current, int cursor) {
    return current == '\\' && cursor + 1 < numberFormat.length();
  }

  private static char lowercased(String text, int index) {
    return Character.toLowerCase(text.charAt(index));
  }

  private static @Nullable BracketSection readBracketSection(String numberFormat, int cursor) {
    if (lowercased(numberFormat, cursor) != '[') {
      return null;
    }
    int closing = numberFormat.indexOf(']', cursor + 1);
    if (closing < 0) {
      return null;
    }
    String bracket = numberFormat.substring(cursor + 1, closing).toLowerCase(Locale.ROOT);
    return new BracketSection(bracketContainsTime(bracket) ? "[" + bracket + "]" : "", closing + 1);
  }

  private static boolean bracketContainsTime(String bracket) {
    return bracket.matches("(?:h{1,2}|m{1,2}|s{1,2})");
  }

  private record BracketSection(String text, int nextIndex) {}
}
