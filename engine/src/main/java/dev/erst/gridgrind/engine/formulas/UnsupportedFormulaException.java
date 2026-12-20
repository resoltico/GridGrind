package dev.erst.gridgrind.engine.formulas;

/** Signals an unsupported formula or workbook structure required to evaluate it. */
public sealed class UnsupportedFormulaException extends IllegalArgumentException
    implements FormulaException permits ArrayFormulaStructureException {
  private static final long serialVersionUID = 1L;

  private final String sheetName;
  private final String address;
  private final String formula;

  /** Creates the exception for the unsupported formula function at the given sheet location. */
  public UnsupportedFormulaException(
      String sheetName,
      String address,
      String formula,
      String message,
      @org.jspecify.annotations.Nullable Throwable cause) {
    super(message, cause);
    this.sheetName = sheetName;
    this.address = address;
    this.formula = formula;
  }

  @Override
  public String sheetName() {
    return sheetName;
  }

  @Override
  public String address() {
    return address;
  }

  @Override
  public String formula() {
    return formula;
  }
}
