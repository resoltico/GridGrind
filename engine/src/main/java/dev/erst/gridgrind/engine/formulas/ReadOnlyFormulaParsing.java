package dev.erst.gridgrind.engine.formulas;

import java.util.function.BiFunction;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.EvaluationName;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.formula.FormulaParsingWorkbook;
import org.apache.poi.ss.formula.SheetIdentifier;
import org.apache.poi.ss.formula.ptg.Area3DPxg;
import org.apache.poi.ss.formula.ptg.NameXPxg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.Ref3DPxg;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.usermodel.Table;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.jspecify.annotations.Nullable;

/** Prevents formula parsing from adding workbook symbols or external links. */
record ReadOnlyFormulaParsing(
    BiFunction<String, Integer, @Nullable EvaluationName> resolveName,
    XSSFEvaluationWorkbook nativeWorkbook)
    implements FormulaParsingWorkbook {
  @Override
  public @Nullable EvaluationName getName(String name, int scope) {
    return resolveName.apply(name, scope);
  }

  @Override
  public Name createName() {
    throw unavailableSymbol();
  }

  @Override
  public @Nullable Table getTable(String name) {
    return nativeWorkbook.getTable(name);
  }

  @Override
  public Ptg getNameXPtg(String name, @Nullable SheetIdentifier sheet) {
    if (sheet == null) return new NameXPxg(name);
    var qualifier = sheet.getSheetIdentifier();
    return new NameXPxg(
        externalMarker(sheet), qualifier == null ? null : qualifier.getName(), name);
  }

  @Override
  public Ptg get3DReferencePtg(CellReference cell, SheetIdentifier sheet) {
    return new Ref3DPxg(externalMarker(sheet), sheet, cell);
  }

  @Override
  public Ptg get3DReferencePtg(AreaReference area, SheetIdentifier sheet) {
    return new Area3DPxg(externalMarker(sheet), sheet, area);
  }

  @Override
  public int getExternalSheetIndex(String sheetName) {
    throw unavailableSymbol();
  }

  @Override
  public int getExternalSheetIndex(String book, String sheetName) {
    throw unavailableSymbol();
  }

  @Override
  public SpreadsheetVersion getSpreadsheetVersion() {
    return SpreadsheetVersion.EXCEL2007;
  }

  private static int externalMarker(SheetIdentifier sheet) {
    return sheet.getBookName() == null ? -1 : 1;
  }

  private static FormulaParseException unavailableSymbol() {
    return new FormulaParseException(
        "Source-dependency analysis cannot register workbook symbols.");
  }
}
