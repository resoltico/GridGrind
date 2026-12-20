package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;
import java.nio.file.Path;
import java.util.zip.ZipFile;
import javax.xml.XMLConstants;
import javax.xml.parsers.DocumentBuilderFactory;
import javax.xml.parsers.ParserConfigurationException;
import javax.xml.xpath.XPathExpressionException;
import javax.xml.xpath.XPathFactory;
import org.xml.sax.SAXException;

/** Checks saved example facts directly in OOXML without the production workbook reader. */
final class PublishedWorkbookChecks {
  private PublishedWorkbookChecks() {}

  static void verify(Path workbook) throws IOException {
    switch (workbook.getFileName().toString()) {
      case "gridgrind-budget.xlsx" ->
          assertEquals(
              61.0,
              Double.parseDouble(
                  xml(
                      workbook,
                      "xl/worksheets/sheet1.xml",
                      "//*[local-name()='c'][@r='B4']/*[local-name()='v']")));
      case "gridgrind-chart.xlsx" -> {
        assertEquals(
            19.0,
            Double.parseDouble(
                xml(
                    workbook,
                    "xl/worksheets/sheet1.xml",
                    "//*[local-name()='c'][@r='C2']/*[local-name()='v']")));
        assertEquals(
            19.0,
            Double.parseDouble(
                xml(
                    workbook,
                    "xl/charts/chart1.xml",
                    "//*[local-name()='numRef'][*[local-name()='f']=\"'gridgrind-chart.xlsx'!ChartActual\"]"
                        + "/*[local-name()='numCache']/*[local-name()='pt'][@idx='0']/*[local-name()='v']")));
        assertEquals(
            "Jan",
            xml(
                workbook,
                "xl/charts/chart1.xml",
                "//*[local-name()='strRef'][*[local-name()='f']=\"'gridgrind-chart.xlsx'!ChartCategories\"]"
                    + "/*[local-name()='strCache']/*[local-name()='pt'][@idx='0']/*[local-name()='v']"));
      }
      case "gridgrind-pivot.xlsx" -> {
        assertEquals(
            "0", xml(workbook, "xl/worksheets/sheet2.xml", "count(//*[local-name()='row'])"));
        assertTrue(
            java.util.Set.of("1", "true")
                .contains(
                    xml(workbook, "xl/pivotCache/pivotCacheDefinition1.xml", "/*/@refreshOnLoad")));
      }
      case "gridgrind-sheet-maintenance.xlsx" -> {
        String range =
            xml(workbook, "xl/workbook.xml", "//*[local-name()='definedName'][@name='CopyOwners']");
        assertTrue(range.endsWith("$A$3:$A$4"), range);
        assertEquals(
            "Ready", xml(workbook, "xl/worksheets/sheet2.xml", "//*[local-name()='filter']/@val"));
        assertEquals(
            "0",
            xml(
                workbook,
                "xl/worksheets/sheet2.xml",
                "count(//*[local-name()='row'][@hidden='1' or @hidden='true'])"));
      }
      default -> {}
    }
  }

  private static String xml(Path workbook, String part, String expression) throws IOException {
    try (ZipFile archive = new ZipFile(workbook.toFile())) {
      var entry = archive.getEntry(part);
      if (entry == null) throw new IOException("Workbook is missing " + part);
      var factory = DocumentBuilderFactory.newNSInstance();
      factory.setFeature(XMLConstants.FEATURE_SECURE_PROCESSING, true);
      factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_DTD, "");
      factory.setAttribute(XMLConstants.ACCESS_EXTERNAL_SCHEMA, "");
      try (var input = archive.getInputStream(entry)) {
        return XPathFactory.newInstance()
            .newXPath()
            .evaluate(expression, factory.newDocumentBuilder().parse(input));
      }
    } catch (ParserConfigurationException | SAXException | XPathExpressionException failure) {
      throw new IOException("Could not verify " + part, failure);
    }
  }
}
