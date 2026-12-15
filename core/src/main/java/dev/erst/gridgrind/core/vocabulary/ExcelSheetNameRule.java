package dev.erst.gridgrind.core.vocabulary;

/** Stable sheet-name rule identifiers for Excel-facing validation. */
public enum ExcelSheetNameRule {
  BLANK,
  RESERVED_HISTORY,
  TOO_LONG,
  BOUNDARY_QUOTE,
  INVALID_CHARACTER
}
