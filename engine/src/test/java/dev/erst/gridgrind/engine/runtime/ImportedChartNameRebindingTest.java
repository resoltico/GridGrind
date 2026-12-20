package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.engine.charts.ChartCaches;
import java.io.IOException;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

/** Checks the identity boundary between self-qualified and genuinely external chart names. */
class ImportedChartNameRebindingTest {
  @Test
  void rebindsTheLocalNameAndPreservesAnExternalLinkAndBothCaches() throws IOException {
    try (var workbook = new XSSFWorkbook();
        var external = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      name(workbook, -1, "Values");
      external.createSheet("Data");
      name(external, -1, "Values");
      workbook.linkExternalWorkbook("external.xlsx", external);
      var chart = chart(sheet);
      var first = reference(chart, "'source.xlsx'!Values", "4", false);
      var second = reference(chart, "[1]!Values", "7", true);

      var planned = ChartCaches.rebindSelfReferences(sheet, chart, "source.xlsx", "today's.xlsx");

      assertTrue(planned.isPresent());
      assertEquals("'today''s.xlsx'!Values", first.getF());
      assertEquals("[1]!Values", second.getF());
      assertEquals("4", first.getNumCache().getPtArray(0).getV());
      assertEquals("7", second.getNumCache().getPtArray(0).getV());
    }
  }

  @Test
  void refusesWhenAnExternalWorkbookCouldOwnTheSameQualifier() throws IOException {
    try (var workbook = new XSSFWorkbook();
        var external = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      name(workbook, -1, "Values");
      external.createSheet("Data");
      name(external, -1, "Values");
      workbook.linkExternalWorkbook("source.xlsx", external);
      var chart = chart(sheet);
      var ref = reference(chart, "'source.xlsx'!Values", "4", false);

      var failure =
          assertThrows(
              IllegalArgumentException.class,
              () -> ChartCaches.rebindSelfReferences(sheet, chart, "source.xlsx", "saved.xlsx"));

      assertTrue(failure.getMessage().contains("Cannot establish the chart name reference"));
      assertEquals("'source.xlsx'!Values", ref.getF());
    }
  }

  @Test
  void stagedVerificationRefusesAFalseChartPointCount() throws IOException {
    try (var workbook = new XSSFWorkbook()) {
      var sheet = workbook.createSheet("Data");
      sheet.createRow(0).createCell(0).setCellValue(4);
      var chart = chart(sheet);
      var ref = reference(chart, "Data!$A$1", "4", false);
      ChartCaches.process(sheet, chart, java.util.Optional.empty(), true);
      ref.getNumCache().getPtCount().setVal(0);
      assertThrows(
          IllegalArgumentException.class,
          () -> ChartCaches.process(sheet, chart, java.util.Optional.empty(), true));
    }
  }

  private static void name(XSSFWorkbook workbook, int scope, String spelling) {
    var name = workbook.createName();
    name.setSheetIndex(scope);
    name.setNameName(spelling);
    name.setRefersToFormula("Data!$A$1");
  }

  private static org.apache.poi.xssf.usermodel.XSSFChart chart(XSSFSheet sheet) {
    var drawing = sheet.createDrawingPatriarch();
    return drawing.createChart(drawing.createAnchor(0, 0, 0, 0, 1, 1, 8, 8));
  }

  private static org.openxmlformats.schemas.drawingml.x2006.chart.CTNumRef reference(
      org.apache.poi.xssf.usermodel.XSSFChart chart,
      String expression,
      String value,
      boolean additional) {
    var plot = chart.getCTChart().getPlotArea();
    var bar = additional ? plot.getBarChartArray(0) : plot.addNewBarChart();
    var number = bar.addNewSer().addNewVal().addNewNumRef();
    number.setF(expression);
    var cache = number.addNewNumCache();
    cache.addNewPtCount().setVal(1);
    var point = cache.addNewPt();
    point.setIdx(0);
    point.setV(value);
    return number;
  }
}
