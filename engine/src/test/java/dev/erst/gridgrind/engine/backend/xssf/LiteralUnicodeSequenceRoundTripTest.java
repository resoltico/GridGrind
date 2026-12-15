package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;

import dev.erst.gridgrind.core.model.drawing.ResolvedComment;
import dev.erst.gridgrind.core.model.style.ResolvedRichText;
import dev.erst.gridgrind.core.model.style.ResolvedRichTextRun;
import dev.erst.gridgrind.engine.comments.CommentAdapter;
import dev.erst.gridgrind.engine.styles.StyleAdapter;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Optional;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellRangeAddressList;
import org.apache.poi.xssf.usermodel.XSSFClientAnchor;
import org.apache.poi.xssf.usermodel.XSSFSimpleShape;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Checks the stored and reopened meaning of text that resembles an OOXML escape. */
class LiteralUnicodeSequenceRoundTripTest {
  private static final String LITERAL = "_x0041_ _x000D_ _x005F_ _xZZZZ_";

  @TempDir Path directory;

  @Test
  void cellAndCommentKeepLiteralEscapeSequences() throws Exception {
    Path file = directory.resolve("literal.xlsx");
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      var sheet = workbook.xssfWorkbook().createSheet("Text");
      sheet.createRow(0).createCell(0).setCellValue(LITERAL);
      new CommentAdapter(sheet)
          .setComment(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("A1"),
              new ResolvedComment(LITERAL, LITERAL, false));
      try (var output = Files.newOutputStream(file)) {
        workbook.xssfWorkbook().write(output);
      }
    }
    try (XSSFWorkbook reopened = new XSSFWorkbook(file.toFile())) {
      var cell = reopened.getSheet("Text").getRow(0).getCell(0);
      assertEquals(LITERAL, cell.getStringCellValue());
      assertEquals(LITERAL, cell.getCellComment().getString().getString());
      assertEquals(LITERAL, cell.getCellComment().getAuthor());
    }
  }

  @Test
  void commentEscapeSequenceSplitAcrossRichTextRunsStaysLiteral() throws Exception {
    Path file = directory.resolve("rich-comment.xlsx");
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      var sheet = workbook.xssfWorkbook().createSheet("Text");
      var runs =
          new ResolvedRichText(
              List.of(
                  new ResolvedRichTextRun("_x00", Optional.empty()),
                  new ResolvedRichTextRun("41_ _x000D_ _x005F_ _xZZZZ_", Optional.empty())));
      new CommentAdapter(sheet)
          .setComment(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("A1"),
              new ResolvedComment(
                  LITERAL, "GridGrind", false, Optional.of(runs), Optional.empty()));
      try (var output = Files.newOutputStream(file)) {
        workbook.xssfWorkbook().write(output);
      }
    }
    try (XSSFWorkbook reopened = new XSSFWorkbook(file.toFile())) {
      var cell = reopened.getSheet("Text").getRow(0).getCell(0);
      assertEquals(LITERAL, cell.getCellComment().getString().getString());
      assertEquals(
          LITERAL,
          new CommentAdapter(reopened.getSheet("Text"))
              .comments(List.of(new dev.erst.gridgrind.core.vocabulary.CellAddress("A1")))
              .getFirst()
              .comment()
              .text());
    }
  }

  @Test
  void cellEscapeSequenceSplitAcrossRichTextRunsStaysLiteral() throws Exception {
    Path file = directory.resolve("rich-cell.xlsx");
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      var sheet = workbook.xssfWorkbook().createSheet("Text");
      var runs =
          new ResolvedRichText(
              List.of(
                  new ResolvedRichTextRun("_x00", Optional.empty()),
                  new ResolvedRichTextRun("41_ _x000D_ _x005F_ _xZZZZ_", Optional.empty())));
      sheet
          .createRow(0)
          .createCell(0)
          .setCellValue(StyleAdapter.toPoiRichText(workbook.xssfWorkbook(), runs));
      try (var output = Files.newOutputStream(file)) {
        workbook.xssfWorkbook().write(output);
      }
    }
    try (XSSFWorkbook reopened = new XSSFWorkbook(file.toFile())) {
      assertEquals(LITERAL, reopened.getSheet("Text").getRow(0).getCell(0).getStringCellValue());
    }
  }

  @Test
  @SuppressWarnings(
      "PMD.CloseResource") // The XssfWorkbook wrapper owns and closes this POI workbook.
  void otherPoiTextFieldsThatDoNotDecodeEscapesStayLiteral() throws Exception {
    Path file = directory.resolve("other-text.xlsx");
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      XSSFWorkbook poi = workbook.xssfWorkbook();
      var sheet = poi.createSheet("Text");
      sheet.getHeader().setCenter(LITERAL);
      sheet.getFooter().setCenter(LITERAL);
      var helper = sheet.getDataValidationHelper();
      var validation =
          helper.createValidation(
              helper.createExplicitListConstraint(new String[] {"a", "b"}),
              new CellRangeAddressList(0, 0, 0, 0));
      validation.createPromptBox(LITERAL, LITERAL);
      validation.createErrorBox(LITERAL, LITERAL);
      sheet.addValidationData(validation);
      var name = poi.createName();
      name.setNameName("TextName");
      name.setRefersToFormula("Text!$A$1");
      name.setComment(LITERAL);
      var properties = poi.getProperties().getCoreProperties();
      properties.setTitle(LITERAL);
      properties.setSubjectProperty(LITERAL);
      properties.setDescription(LITERAL);
      try (var output = Files.newOutputStream(file)) {
        poi.write(output);
      }
    }
    try (XSSFWorkbook reopened = new XSSFWorkbook(file.toFile())) {
      var sheet = reopened.getSheet("Text");
      assertEquals(LITERAL, sheet.getHeader().getCenter());
      assertEquals(LITERAL, sheet.getFooter().getCenter());
      var validation = sheet.getDataValidations().getFirst();
      assertEquals(LITERAL, validation.getPromptBoxTitle());
      assertEquals(LITERAL, validation.getPromptBoxText());
      assertEquals(LITERAL, validation.getErrorBoxTitle());
      assertEquals(LITERAL, validation.getErrorBoxText());
      assertEquals(LITERAL, reopened.getName("TextName").getComment());
      var properties = reopened.getProperties().getCoreProperties();
      assertEquals(LITERAL, properties.getTitle());
      assertEquals(LITERAL, properties.getSubject());
      assertEquals(LITERAL, properties.getDescription());
    }
  }

  @Test
  void shapeAndChartTitlesStayLiteral() throws Exception {
    Path file = directory.resolve("drawing-text.xlsx");
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      var sheet = workbook.xssfWorkbook().createSheet("Text");
      var drawing = sheet.createDrawingPatriarch();
      XSSFSimpleShape shape =
          drawing.createSimpleShape(new XSSFClientAnchor(0, 0, 0, 0, 1, 1, 4, 4));
      shape.setText(LITERAL);
      var chart = drawing.createChart(new XSSFClientAnchor(0, 0, 0, 0, 5, 1, 10, 8));
      chart.setTitleText(org.apache.poi.xssf.usermodel.XSSFRichTextString.utfEncode(LITERAL));
      try (var output = Files.newOutputStream(file)) {
        workbook.xssfWorkbook().write(output);
      }
    }
    try (XSSFWorkbook reopened = new XSSFWorkbook(file.toFile())) {
      var drawing = reopened.getSheet("Text").getDrawingPatriarch();
      assertEquals(
          LITERAL,
          drawing.getShapes().stream()
              .filter(XSSFSimpleShape.class::isInstance)
              .map(XSSFSimpleShape.class::cast)
              .findFirst()
              .orElseThrow()
              .getText());
      assertEquals(LITERAL, drawing.getCharts().getFirst().getTitleText().getString());
    }
  }

  @Test
  void tableColumnHeaderStaysLiteral() throws Exception {
    Path file = directory.resolve("table-text.xlsx");
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      var sheet = workbook.xssfWorkbook().createSheet("Text");
      sheet.createRow(0).createCell(0).setCellValue(LITERAL);
      sheet.createRow(1).createCell(0).setCellValue("value");
      var table = sheet.createTable(new AreaReference("A1:A2", SpreadsheetVersion.EXCEL2007));
      table.setName("TextTable");
      table.setDisplayName("TextTable");
      table.updateHeaders();
      try (var output = Files.newOutputStream(file)) {
        workbook.xssfWorkbook().write(output);
      }
    }
    try (XSSFWorkbook reopened = new XSSFWorkbook(file.toFile())) {
      var sheet = reopened.getSheet("Text");
      assertEquals(LITERAL, sheet.getRow(0).getCell(0).getStringCellValue());
      assertEquals(LITERAL, sheet.getTables().getFirst().getColumns().getFirst().getName());
    }
  }
}
