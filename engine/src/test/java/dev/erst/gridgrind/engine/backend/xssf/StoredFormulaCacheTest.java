package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.value.CellValue;
import dev.erst.gridgrind.engine.cells.StoredFormulaCache;
import dev.erst.gridgrind.engine.charts.source.ChartSources;
import java.io.IOException;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellType;

/** Checks typed formula-cache facts against native worksheet XML and chart scalar conversion. */
class StoredFormulaCacheTest {
  @Test
  void rejectsAbsentEmptyAndUnusableNumbersWhileAcceptingAnExplicitZero() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var cell = workbook.createSheet("Data").createRow(0).createCell(0);
      var xml = cell.getCTCell();
      cell.setCellFormula("2*2");
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      xml.setV("");
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      assertThrows(IllegalArgumentException.class, () -> ChartSources.scalarFromFormula(cell));
      xml.setV("NaN");
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      xml.setV("1e999");
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      xml.setV("1e-999");
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      assertThrows(IllegalArgumentException.class, () -> ChartSources.scalarFromFormula(cell));
      xml.setV("-1e-999");
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      xml.setV("4.9e-324");
      assertEquals(
          new CellValue.NumberValue(Double.MIN_VALUE), StoredFormulaCache.read(cell).orElseThrow());
      xml.setV("1.7976931348623157e308");
      assertEquals(
          new CellValue.NumberValue(Double.MAX_VALUE), StoredFormulaCache.read(cell).orElseThrow());
      xml.setV("0e-999");
      assertEquals(new CellValue.NumberValue(0), StoredFormulaCache.read(cell).orElseThrow());
      xml.setV("0");
      assertEquals(new CellValue.NumberValue(0), StoredFormulaCache.read(cell).orElseThrow());
      assertEquals(
          new ChartSources.CellScalar(ChartSources.CellScalarKind.NUMERIC, null, 0),
          ChartSources.scalarFromFormula(cell));
    }
  }

  @Test
  void acceptsExplicitEmptyTextAndTypedBooleanAndErrorsOnlyWhenValid() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var cell = workbook.createSheet("Data").createRow(0).createCell(0);
      var xml = cell.getCTCell();
      cell.setCellFormula("2*2");
      xml.setT(STCellType.STR);
      xml.setV("");
      assertEquals(new CellValue.Text(""), StoredFormulaCache.read(cell).orElseThrow());
      assertEquals(
          new ChartSources.CellScalar(ChartSources.CellScalarKind.STRING, "", 0),
          ChartSources.scalarFromFormula(cell, null));
      xml.setV("hello");
      assertEquals(new CellValue.Text("hello"), StoredFormulaCache.read(cell).orElseThrow());
      xml.setT(STCellType.B);
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      xml.setV("true");
      assertEquals(new CellValue.BooleanValue(true), StoredFormulaCache.read(cell).orElseThrow());
      assertEquals(
          new ChartSources.CellScalar(ChartSources.CellScalarKind.STRING, "true", 0),
          ChartSources.scalarFromFormula(cell));
      xml.setV("0");
      assertEquals(new CellValue.BooleanValue(false), StoredFormulaCache.read(cell).orElseThrow());
      xml.setT(STCellType.E);
      assertTrue(StoredFormulaCache.read(cell).isEmpty());
      xml.setV("#N/A");
      assertEquals(new CellValue.ErrorValue("#N/A"), StoredFormulaCache.read(cell).orElseThrow());
      assertThrows(IllegalArgumentException.class, () -> ChartSources.scalarFromFormula(cell));
    }
  }
}
