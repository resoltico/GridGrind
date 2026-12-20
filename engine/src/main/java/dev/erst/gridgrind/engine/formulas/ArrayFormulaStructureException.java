package dev.erst.gridgrind.engine.formulas;

import dev.erst.gridgrind.core.limits.Limit;

/** Identifies an array declaration that cannot establish its actual worksheet members. */
public final class ArrayFormulaStructureException extends UnsupportedFormulaException {
  private static final long serialVersionUID = 1L;

  private final boolean missingMember;

  /** Carries the stored array master's identity. The message identifies any affected member. */
  public ArrayFormulaStructureException(
      String sheetName,
      String masterAddress,
      String formula,
      String message,
      boolean missingMember) {
    super(sheetName, masterAddress, formula, message, null);
    this.missingMember = missingMember;
  }

  /** Gives the repair for the failed worksheet structure. */
  public String resolution() {
    if (missingMember) {
      return "Restore the missing array member records in the source workbook. "
          + "To remove the entire group instead, use CLEAR_ARRAY_FORMULA for a group of at most "
          + Limit.MAX_MATERIALIZED_WORK_ITEMS
          + " cells before retrying.";
    }
    return "Repair the array declaration and its member cells in the source workbook, "
        + "or use a corrected workbook.";
  }
}
