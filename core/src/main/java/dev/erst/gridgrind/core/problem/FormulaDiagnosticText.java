package dev.erst.gridgrind.core.problem;

import java.text.BreakIterator;
import java.util.Locale;
import java.util.Objects;

/** Bounded rendering of formula text in public problem details. */
public final class FormulaDiagnosticText {
  private static final int MAX_GRAPHEMES = 120;

  private FormulaDiagnosticText() {}

  /** Truncates only at a grapheme boundary and identifies omitted text. */
  public static String preview(String formula) {
    String value = Objects.requireNonNull(formula, "formula must not be null");
    BreakIterator breaks = BreakIterator.getCharacterInstance(Locale.ROOT);
    breaks.setText(value);
    int boundary = breaks.first();
    int count = 0;
    while (count < MAX_GRAPHEMES && boundary != BreakIterator.DONE) {
      boundary = breaks.next();
      count++;
    }
    if (boundary == BreakIterator.DONE || boundary == value.length()) return value;
    return value.substring(0, boundary)
        + "… [truncated; "
        + value.codePointCount(0, value.length())
        + " code points total]";
  }
}
