package dev.erst.gridgrind.core.problem;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

import org.junit.jupiter.api.Test;

/** Checks that diagnostic previews keep complete Unicode grapheme clusters. */
class FormulaDiagnosticTextTest {
  @Test
  void truncatesLongFormulaAtGraphemeBoundary() {
    String formula = "A".repeat(119) + "e\u0301" + "B".repeat(900);
    String preview = FormulaDiagnosticText.preview(formula);
    assertTrue(preview.startsWith("A".repeat(119) + "e\u0301… [truncated; "));
    assertFalse(preview.contains("B".repeat(20)));
    assertEquals("SUM(A1)", FormulaDiagnosticText.preview("SUM(A1)"));
  }
}
