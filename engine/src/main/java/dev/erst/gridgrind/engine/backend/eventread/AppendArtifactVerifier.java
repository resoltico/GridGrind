package dev.erst.gridgrind.engine.backend.eventread;

import dev.erst.gridgrind.core.model.value.CellRowSpec;
import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.source.TextSourceSpec;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import org.apache.poi.openxml4j.exceptions.OpenXML4JException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.util.XMLHelper;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.xml.sax.Attributes;
import org.xml.sax.InputSource;
import org.xml.sax.SAXException;
import org.xml.sax.helpers.DefaultHandler;

/** Checks append rows against the admitted plan without materializing worksheet cells. */
@SuppressWarnings("PMD.CommentRequired")
public final class AppendArtifactVerifier {
  private static final String SHEET_NAMESPACE =
      "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

  private static final java.util.regex.Pattern NUMBER =
      java.util.regex.Pattern.compile(
          "[+-]?(?:[0-9]+(?:\\.[0-9]*)?|\\.[0-9]+)(?:[Ee][+-]?[0-9]+)?");

  private AppendArtifactVerifier() {}

  public static void verify(Path artifact, WorkbookPlan request) throws IOException {
    Map<String, List<CellRowSpec>> expected = expectedRows(request);
    try (OPCPackage pkg = OPCPackage.open(artifact.toFile(), PackageAccess.READ)) {
      var workbook = org.apache.poi.xssf.usermodel.XSSFWorkbook.requireWorkbookPart(pkg);
      if (!org.apache.poi.xssf.usermodel.XSSFRelation.WORKBOOK
          .getContentType()
          .equals(workbook.getContentType())) {
        throw new IOException("Staged append output requires an .xlsx workbook part.");
      }
      var metadata = EventWorkbookMetadata.workbookMetadata(workbook);
      if (!metadata.sheetNames().equals(List.copyOf(expected.keySet()))
          || metadata.sheets().stream()
              .anyMatch(sheet ->
                  sheet.visibility()
                      != dev.erst.gridgrind.core.vocabulary.ExcelSheetVisibility.VISIBLE)) {
        throw new IOException("Staged append workbook sheets do not match the admitted plan.");
      }
      for (var sheet : metadata.sheets()) {
        var part = sheet.part();
        if (!org.apache.poi.xssf.usermodel.XSSFRelation.WORKSHEET
            .getContentType()
            .equals(part.getContentType())) {
          throw new IOException("Staged append output has an invalid worksheet part.");
        }
        verifySheet(part, java.util.Objects.requireNonNull(expected.get(sheet.name())));
      }
    } catch (OpenXML4JException
        | SAXException
        | javax.xml.parsers.ParserConfigurationException
        | IllegalArgumentException failure) {
      throw new IOException("Staged append workbook does not match the admitted plan.", failure);
    }
  }

  private static void verifySheet(
      org.apache.poi.openxml4j.opc.PackagePart part, List<CellRowSpec> expected)
      throws IOException, SAXException, javax.xml.parsers.ParserConfigurationException {
    try (InputStream input = part.getInputStream()) {
      var verifier = new Rows(expected);
      var parser = XMLHelper.newXMLReader();
      parser.setContentHandler(verifier);
      parser.parse(new InputSource(input));
      verifier.complete();
    }
  }

  @SuppressWarnings({"PMD.UseConcurrentHashMap", "PMD.AvoidInstantiatingObjectsInLoops"})
  // The verifier retains one ordered list of authored row references per sheet.
  private static Map<String, List<CellRowSpec>> expectedRows(WorkbookPlan request) {
    Map<String, List<CellRowSpec>> sheets = new LinkedHashMap<>();
    for (var step : request.steps()) {
      var mutation = (MutationStep) step;
      String requested = ((SheetSelector.ByName) mutation.target()).name().value();
      // Replay the sheet namespace in plan order, using only the spelling that created each sheet.
      var name =
          sheets.containsKey(requested)
              ? java.util.Optional.of(requested)
              : dev.erst.gridgrind.core.semantics.StoredIdentifier.resolve(
                      requested, sheets.keySet(), java.util.function.Function.identity())
                  .unique("sheet " + requested);
      switch (mutation.action()) {
        case WorkbookMutationAction.EnsureSheet _ ->
            sheets.computeIfAbsent(name.orElse(requested), _ -> new ArrayList<>());
        case CellMutationAction.AppendRow row ->
            java.util.Objects.requireNonNull(sheets.get(name.orElseThrow())).add(row.values());
        default -> throw new IllegalStateException("Non-append operation in the bounded verifier.");
      }
    }
    return sheets;
  }

  private static final class Rows extends DefaultHandler {
    private final List<CellRowSpec> expected;
    private List<CellValueSpec> row = List.of();

    @SuppressWarnings(
        "PMD.AvoidStringBufferField") // One bounded cell buffer per worksheet SAX reader.
    private final StringBuilder content = new StringBuilder();

    private int rowNumber;
    private int column;
    private boolean readingValue;
    private String cellType = "";
    private int depth;
    private boolean worksheet;
    private boolean sheetData;
    private boolean inSheetData;
    private boolean inInlineString;
    private boolean hasValue;

    Rows(List<CellRowSpec> expected) {
      this.expected = expected;
    }

    @Override
    public void startElement(String uri, String name, String qualified, Attributes attributes)
        throws SAXException {
      depth++;
      if (depth == 1) {
        require(
            SHEET_NAMESPACE.equals(uri) && "worksheet".equals(name), "Expected worksheet root.");
        worksheet = true;
        return;
      }
      if (!SHEET_NAMESPACE.equals(uri)) {
        require(!inSheetData, "Foreign element in worksheet data.");
        return;
      }
      if ("sheetData".equals(name)) {
        require(depth == 2 && !sheetData, "Expected one worksheet sheetData element.");
        sheetData = true;
        inSheetData = true;
        return;
      }
      if (!inSheetData) {
        require(!"row".equals(name) && !"c".equals(name), "Worksheet cells must be in sheetData.");
        return;
      }
      switch (name) {
        case "row" -> startRow(attributes);
        case "c" -> startCell(attributes);
        case "is" -> {
          require(
              depth == 5 && "inlineStr".equals(cellType) && !hasValue, "Invalid inline string.");
          inInlineString = true;
        }
        case "v" -> startValue(depth == 5 && !"inlineStr".equals(cellType));
        case "t" -> startValue(depth == 6 && inInlineString);
        default -> throw new SAXException("Unexpected element in scalar append data.");
      }
    }

    private void startRow(Attributes attributes) throws SAXException {
      require(depth == 3 && rowNumber < expected.size(), "Unexpected worksheet row.");
      row = expected.get(rowNumber).toCellInputs();
      rowNumber++;
      require(Integer.toString(rowNumber).equals(attributes.getValue("r")), "Wrong row address.");
      column = 0;
    }

    private void startCell(Attributes attributes) throws SAXException {
      require(depth == 4 && column < row.size(), "Unexpected worksheet cell.");
      String address =
          org.apache.poi.ss.util.CellReference.convertNumToColString(column) + rowNumber;
      require(address.equals(attributes.getValue("r")), "Wrong cell address.");
      cellType = java.util.Objects.requireNonNullElse(attributes.getValue("t"), "n");
      String style = attributes.getValue("s");
      require(style == null || "0".equals(style), "Unexpected append cell style.");
      content.setLength(0);
      hasValue = false;
    }

    private void startValue(boolean validLocation) throws SAXException {
      require(validLocation && !hasValue, "Unexpected cell content.");
      hasValue = true;
      readingValue = true;
    }

    @Override
    public void characters(char[] text, int start, int length) throws SAXException {
      if (!readingValue) {
        if (inSheetData) {
          for (int i = start; i < start + length; i++) {
            require(Character.isWhitespace(text[i]), "Unexpected worksheet data text.");
          }
        }
        return;
      }
      require(content.length() + length <= 7 * 32_767, "Append cell content exceeds its bound.");
      content.append(text, start, length);
    }

    @Override
    public void endElement(String uri, String name, String qualified) throws SAXException {
      if (inSheetData) {
        switch (name) {
          case "t", "v" -> readingValue = false;
          case "is" -> inInlineString = false;
          case "c" -> {
            require(
                hasValue && matches(row.get(column), cellType, content.toString()),
                "Staged cell "
                    + rowNumber
                    + "/"
                    + (column + 1)
                    + " differs from the appended value.");
            column++;
          }
          case "row" -> require(column == row.size(), "Append row is missing cells.");
          case "sheetData" -> inSheetData = false;
          default -> throw new SAXException("Unexpected element in scalar append data.");
        }
      }
      depth--;
    }

    private static boolean matches(CellValueSpec expected, String type, String content) {
      return switch (expected) {
        case CellValueSpec.NumberValue number ->
            "n".equals(type)
                && NUMBER.matcher(content).matches()
                && Double.parseDouble(content) == number.value();
        case CellValueSpec.BooleanValue flag ->
            "b".equals(type) && (flag.value() ? "1" : "0").equals(content);
        case CellValueSpec.Text text ->
            "inlineStr".equals(type)
                && ((TextSourceSpec.Inline) text.value())
                    .text()
                    .equals(new XSSFRichTextString(content).getString());
        default -> false;
      };
    }

    void complete() throws SAXException {
      require(
          worksheet && sheetData && depth == 0 && !inSheetData && rowNumber == expected.size(),
          "Append worksheet is incomplete.");
    }

    private static void require(boolean valid, String message) throws SAXException {
      if (!valid) throw new SAXException(message);
    }
  }
}
