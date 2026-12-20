package dev.erst.gridgrind.engine.layout;

import dev.erst.gridgrind.core.limits.Limit;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaShifter;
import org.apache.poi.xssf.usermodel.XSSFSheet;

/** The worksheet coordinate band moved by an insertion, deletion or shift. */
public record WorksheetAxisShift(Axis axis, int firstMoved, int lastMoved, int delta) {
  /** The axes of a worksheet. */
  public enum Axis {
    ROW(Limit.MAX_ROW_INDEX),
    COLUMN(Limit.MAX_COLUMN_INDEX);

    private final int maximumIndex;

    Axis(int maximumIndex) {
      this.maximumIndex = maximumIndex;
    }
  }

  /** The source coordinates whose destinations fit in the worksheet. */
  public static WorksheetAxisShift insertion(Axis axis, int first, int count) {
    return new WorksheetAxisShift(axis, first, axis.maximumIndex - count, count);
  }

  /** A virtual blank band above the coordinate ceiling covers a deletion at the edge. */
  public static WorksheetAxisShift deletion(Axis axis, int first, int last) {
    int count = last - first + 1;
    return new WorksheetAxisShift(
        axis, last + 1, Math.max(axis.maximumIndex, last + count), -count);
  }

  /** Returns the native reference transformer for the same worksheet coordinate band. */
  public FormulaShifter formulasFor(XSSFSheet sheet) {
    if (firstMoved > lastMoved) {
      throw new IllegalArgumentException(
          "The insertion would shift coordinates beyond the maximum "
              + axis.name().toLowerCase(java.util.Locale.ROOT)
              + ".");
    }
    int sheetIndex = sheet.getWorkbook().getSheetIndex(sheet);
    String name = sheet.getSheetName();
    return switch (axis) {
      case ROW ->
          FormulaShifter.createForRowShift(
              sheetIndex, name, firstMoved, lastMoved, delta, SpreadsheetVersion.EXCEL2007);
      case COLUMN ->
          FormulaShifter.createForColumnShift(
              sheetIndex, name, firstMoved, lastMoved, delta, SpreadsheetVersion.EXCEL2007);
    };
  }
}
