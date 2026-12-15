package dev.erst.gridgrind.core.problem;

/** Stable codes for non-fatal protocol warnings. */
public enum GridGrindWarningCode {
  UNQUOTED_SHEET_NAME_IN_FORMULA,
  DIRECT_SELF_REFERENCE,
  NON_PORTABLE_ABSOLUTE_PATH,
  SECRET_TRAILING_LINE_BREAK,
  UTF8_BOM_IGNORED,
  PROGRESS_SINK_FAILED,
  FORMULA_NOT_EVALUATED
}
