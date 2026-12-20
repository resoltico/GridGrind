package dev.erst.gridgrind.engine.cells;

import dev.erst.gridgrind.core.model.value.CellValue;
import dev.erst.gridgrind.core.vocabulary.ExcelStoredCellErrorLiteral;
import java.util.Optional;
import java.util.regex.Pattern;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellType;

/** Decodes only an explicitly stored, usable OOXML formula cache. */
public final class StoredFormulaCache {
  private static final Pattern DECIMAL =
      Pattern.compile("[+-]?(?:[0-9]+(?:\\.[0-9]*)?|\\.[0-9]+)(?:[Ee][+-]?[0-9]+)?");

  private StoredFormulaCache() {}

  /** Reports the stored scalar when both its lexical representation and type are supported. */
  public static Optional<CellValue> read(XSSFCell cell) {
    var nativeCell = cell.getCTCell();
    String raw = nativeCell.getV();
    if (!nativeCell.isSetV() || raw == null) return Optional.empty();
    STCellType.Enum type = nativeCell.getT();
    if (type == null || STCellType.N.equals(type)) return number(raw);
    if (STCellType.STR.equals(type))
      return Optional.of(new CellValue.Text(cell.getStringCellValue()));
    if (STCellType.B.equals(type)) {
      return switch (raw) {
        case "1", "true" -> Optional.of(new CellValue.BooleanValue(true));
        case "0", "false" -> Optional.of(new CellValue.BooleanValue(false));
        default -> Optional.empty();
      };
    }
    if (STCellType.E.equals(type)
        && ExcelStoredCellErrorLiteral.orderedWireValues().contains(raw)) {
      return Optional.of(new CellValue.ErrorValue(raw));
    }
    if (STCellType.S.equals(type)) return sharedString(cell, raw);
    return Optional.empty();
  }

  /** Clears the stored formula scalar and its type without changing the expression. */
  public static void clear(XSSFCell cell) {
    var nativeCell = cell.getCTCell();
    if (nativeCell.isSetV()) nativeCell.unsetV();
    if (nativeCell.isSetIs()) nativeCell.unsetIs();
    if (nativeCell.isSetT()) nativeCell.unsetT();
  }

  private static Optional<CellValue> number(String raw) {
    if (!DECIMAL.matcher(raw).matches()) return Optional.empty();
    double number = Double.parseDouble(raw);
    return Double.isFinite(number) && (number != 0.0 || zeroSignificand(raw))
        ? Optional.of(new CellValue.NumberValue(number))
        : Optional.empty();
  }

  private static boolean zeroSignificand(String raw) {
    // Decimal exponent digits do not change whether the significand is zero.
    for (int i = 0; i < raw.length(); i++) {
      char digit = raw.charAt(i);
      if (digit == 'e' || digit == 'E') break;
      if (digit >= '1' && digit <= '9') return false;
    }
    return true;
  }

  private static Optional<CellValue> sharedString(XSSFCell cell, String raw) {
    if (!raw.matches("[0-9]+")) return Optional.empty();
    try {
      int index = Integer.parseInt(raw);
      if (index < cell.getSheet().getWorkbook().getSharedStringSource().getUniqueCount()) {
        return Optional.of(new CellValue.Text(cell.getStringCellValue()));
      }
    } catch (NumberFormatException ignored) {
      // An out-of-range shared string index does not establish a stored scalar.
    }
    return Optional.empty();
  }
}
