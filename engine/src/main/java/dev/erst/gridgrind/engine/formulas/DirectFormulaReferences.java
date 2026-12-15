package dev.erst.gridgrind.engine.formulas;

import dev.erst.gridgrind.core.vocabulary.CellAddress;
import java.util.Arrays;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.EvaluationName;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaParsingWorkbook;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.SheetIdentifier;
import org.apache.poi.ss.formula.ptg.Area2DPtgBase;
import org.apache.poi.ss.formula.ptg.Area3DPxg;
import org.apache.poi.ss.formula.ptg.AreaPtgBase;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.Pxg3D;
import org.apache.poi.ss.formula.ptg.Ref3DPxg;
import org.apache.poi.ss.formula.ptg.RefPtg;
import org.apache.poi.ss.formula.ptg.RefPtgBase;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Table;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellReference;
import org.jspecify.annotations.Nullable;

/** Finds self-references in parsed OOXML formulas without opening a workbook. */
public final class DirectFormulaReferences {
  private DirectFormulaReferences() {}

  /** Reports whether one reference token names or contains the supplied cell. */
  public static boolean containsCell(String formula, String sheet, CellAddress cell) {
    Ptg[] tokens;
    try {
      tokens =
          FormulaParser.parse(
              formula, ReferenceContext.INSTANCE, FormulaType.CELL, -1, cell.rowIndex());
    } catch (RuntimeException failure) {
      // The formula validator owns parse refusals and their diagnostics.
      if (FormulaExceptions.isInvalidFormulaFailure(failure)) {
        return false;
      }
      throw failure;
    }
    return Arrays.stream(tokens).anyMatch(token -> refersToCell(token, sheet, cell));
  }

  private static boolean refersToCell(Ptg token, String sheet, CellAddress cell) {
    return switch (token) {
      case RefPtg reference -> isCell(reference, cell);
      case Area2DPtgBase area -> isInArea(area, cell);
      case Ref3DPxg reference -> isLocalSheet(reference, sheet) && isCell(reference, cell);
      case Area3DPxg area -> isLocalSheet(area, sheet) && isInArea(area, cell);
      default -> false;
    };
  }

  private static boolean isLocalSheet(Pxg3D reference, String sheet) {
    String lastSheet = reference.getLastSheetName();
    return reference.getExternalWorkbookNumber() < 0
        && sheet.equalsIgnoreCase(reference.getSheetName())
        && (lastSheet == null || sheet.equalsIgnoreCase(lastSheet));
  }

  private static boolean isCell(RefPtgBase reference, CellAddress cell) {
    return cell.rowIndex() == reference.getRow() && cell.columnIndex() == reference.getColumn();
  }

  private static boolean isInArea(AreaPtgBase area, CellAddress cell) {
    return cell.rowIndex() >= area.getFirstRow()
        && cell.rowIndex() <= area.getLastRow()
        && cell.columnIndex() >= area.getFirstColumn()
        && cell.columnIndex() <= area.getLastColumn();
  }

  /** Named sheet references parse even when the request has yet to create the sheets. */
  private enum ReferenceContext implements FormulaParsingWorkbook {
    INSTANCE;

    @Override
    public @Nullable EvaluationName getName(String name, int sheetIndex) {
      return null;
    }

    @Override
    public Name createName() {
      throw unavailableSymbol();
    }

    @Override
    public @Nullable Table getTable(String name) {
      return null;
    }

    @Override
    public @Nullable Ptg getNameXPtg(String name, @Nullable SheetIdentifier sheet) {
      return null;
    }

    @Override
    public Ptg get3DReferencePtg(CellReference cell, SheetIdentifier sheet) {
      return new Ref3DPxg(workbookQualifier(sheet), sheet, cell);
    }

    @Override
    public Ptg get3DReferencePtg(AreaReference area, SheetIdentifier sheet) {
      return new Area3DPxg(workbookQualifier(sheet), sheet, area);
    }

    @Override
    public int getExternalSheetIndex(String sheetName) {
      throw unavailableSymbol();
    }

    @Override
    public int getExternalSheetIndex(String workbookName, String sheetName) {
      throw unavailableSymbol();
    }

    @Override
    public SpreadsheetVersion getSpreadsheetVersion() {
      return SpreadsheetVersion.EXCEL2007;
    }

    private static int workbookQualifier(SheetIdentifier sheet) {
      // The parser needs a distinct external marker, without resolving a workbook index.
      return sheet.getBookName() == null ? -1 : 1;
    }

    private static FormulaParseException unavailableSymbol() {
      return new FormulaParseException(
          "Workbook definitions are unavailable during static analysis");
    }
  }
}
