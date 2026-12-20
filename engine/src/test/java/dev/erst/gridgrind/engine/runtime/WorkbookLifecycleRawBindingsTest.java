package dev.erst.gridgrind.engine.runtime;

import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.*;
import static org.junit.jupiter.api.Assertions.*;

import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.WorkbookContentIssue;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.engine.backend.xssf.OoxmlPartMutator;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookArtifactWriteDisposition;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbooks;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.function.UnaryOperator;
import java.util.regex.Pattern;
import java.util.stream.Stream;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;

/** Exercises actual malformed staged bytes before host verification and approved replacement. */
class WorkbookLifecycleRawBindingsTest {
  private static final String RELS = "xl/_rels/workbook.xml.rels";
  private static final Pattern FIRST_SHEET_EDGE =
      Pattern.compile("<Relationship\\b[^>]*Target=\"worksheets/sheet1.xml\"[^>]*/>");

  private static final String TYPES = "[Content_Types].xml";
  private static final Pattern FIRST_SHEET_TYPE =
      Pattern.compile("<Override\\b[^>]*PartName=\"/xl/worksheets/sheet1.xml\"[^>]*/>");

  private static final String ROOT_RELS = "_rels/.rels";
  private static final String SHEET_RELS = "xl/worksheets/_rels/sheet1.xml.rels";
  private static final Pattern WORKBOOK_EDGE =
      Pattern.compile("<Relationship\\b[^>]*Type=\"[^\"]*/officeDocument\"[^>]*/>");

  @ParameterizedTest
  @MethodSource("malformedParts")
  void refusesAmbiguousStagedBytesBeforeHostAcceptance(
      String part,
      UnaryOperator<String> mutatePart,
      WorkbookContentIssue issue,
      String field,
      String expectedPart,
      @TempDir Path workingDirectory)
      throws IOException {
    Path original = workingDirectory.resolve("source.xlsx");
    try (var workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Data");
      workbook.getOrCreateSheet("Look");
      var cell = workbook.xssfWorkbook().getSheetAt(0).createRow(1).createCell(0);
      var link =
          workbook
              .xssfWorkbook()
              .getCreationHelper()
              .createHyperlink(org.apache.poi.common.usermodel.HyperlinkType.URL);
      link.setAddress("https://example.com/data");
      cell.setHyperlink(link);
      ExecutionContextFixtureSupport.saveWorkbook(workbook, original);
    }
    Path malformed = OoxmlPartMutator.rewriteEntry(original, part, mutatePart);
    byte[] approved = Files.readAllBytes(original);
    Path destination = Files.write(workingDirectory.resolve("out.xlsx"), approved);
    Path staged = workingDirectory.resolve("stage.xlsx");
    var source = new WorkbookPlan.WorkbookSource.ExistingFile("source.xlsx");
    var persistence =
        new WorkbookPlan.WorkbookPersistence.SaveAs(
            "out.xlsx", WorkbookPlan.WorkbookPersistence.IfExists.REPLACE_EXISTING);
    var plan =
        request(
            source,
            persistence,
            mutations(
                mutate(
                    new SheetSelector.ByName(new SheetName("Data")),
                    new WorkbookMutationAction.EnsureSheet())));
    var bindings = ExecutionInputBindingsFixtureSupport.bindings(workingDirectory, plan);
    try (var prepared =
        ExecutionInputBindingsFixtureSupport.preparedBindings(workingDirectory, bindings)) {
      prepared
          .access()
          .prepareOutput(
              "out.xlsx", "persistence", WorkbookArtifactWriteDisposition.REPLACE_EXISTING);
      var refusal =
          assertThrows(
              WorkbookContentRefusalException.class,
              () ->
                  ExecutionContextFixtureSupport.workbookSupport(workingDirectory)
                      .persistToBoundOutput(
                          staged,
                          path -> Files.copy(malformed, path),
                          prepared.bindings(),
                          source,
                          persistence,
                          WorkbookArtifactWriteDisposition.REPLACE_EXISTING,
                          (path, reopened) ->
                              fail("Ambiguous staged workbook reached acceptance")));

      assertEquals(issue, refusal.issue());
      var location = refusal.location().orElseThrow();
      assertEquals(expectedPart, location.partName().orElseThrow());
      assertEquals(field, location.fieldName().orElseThrow());
      assertArrayEquals(approved, Files.readAllBytes(destination));
      assertArrayEquals(approved, Files.readAllBytes(original));
      assertFalse(Files.exists(staged));
    }
  }

  private static Stream<Arguments> malformedParts() {
    return Stream.of(
        Arguments.of(
            ROOT_RELS,
            (UnaryOperator<String>) xml -> workbookEdge(xml, _ -> ""),
            WorkbookContentIssue.MISSING_WORKBOOK_ROOT,
            "relationships.officeDocument",
            "/" + ROOT_RELS),
        Arguments.of(
            ROOT_RELS,
            (UnaryOperator<String>)
                xml ->
                    workbookEdge(
                        xml,
                        original ->
                            original.replaceFirst("Id=\"[^\"]*\"", "Id=\"rId99\"") + original),
            WorkbookContentIssue.AMBIGUOUS_WORKBOOK_ROOT,
            "relationships.officeDocument",
            "/" + ROOT_RELS),
        Arguments.of(
            ROOT_RELS,
            (UnaryOperator<String>)
                xml ->
                    workbookEdge(
                        xml,
                        original ->
                            original + original.replaceFirst("Id=\"[^\"]*\"", "Id=\"rId99\"")),
            WorkbookContentIssue.AMBIGUOUS_WORKBOOK_ROOT,
            "relationships.officeDocument",
            "/" + ROOT_RELS),
        Arguments.of(
            ROOT_RELS,
            (UnaryOperator<String>)
                xml ->
                    workbookEdge(
                        xml, original -> original.replace("xl/workbook.xml", "xl/styles.xml")),
            WorkbookContentIssue.INVALID_WORKBOOK_ROOT_PART,
            "relationships.officeDocument.Type",
            "/" + ROOT_RELS),
        Arguments.of(
            "xl/workbook.xml",
            (UnaryOperator<String>)
                _ ->
                    "<styleSheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'/>",
            WorkbookContentIssue.INVALID_WORKBOOK_ROOT_PART,
            "workbook",
            "/xl/workbook.xml"),
        Arguments.of(
            SHEET_RELS,
            (UnaryOperator<String>) xml -> xml.replace("Id=\"rId1\"", "Id=\"rId99\""),
            WorkbookContentIssue.INVALID_HYPERLINK_RELATIONSHIP,
            "worksheet.hyperlinks.hyperlink[1].r:id",
            "/xl/worksheets/sheet1.xml"),
        Arguments.of(
            SHEET_RELS,
            (UnaryOperator<String>)
                xml -> xml.replace("relationships/hyperlink", "relationships/unknown"),
            WorkbookContentIssue.INVALID_HYPERLINK_RELATIONSHIP,
            "worksheet.hyperlinks.hyperlink[1].r:id",
            "/xl/worksheets/sheet1.xml"),
        Arguments.of(
            TYPES,
            (UnaryOperator<String>) xml -> repeatSheetType(xml, true),
            WorkbookContentIssue.DUPLICATE_CONTENT_TYPE_DECLARATION,
            "contentTypes.Override[7].PartName",
            "/" + TYPES),
        Arguments.of(
            TYPES,
            (UnaryOperator<String>) xml -> repeatSheetType(xml, false),
            WorkbookContentIssue.DUPLICATE_CONTENT_TYPE_DECLARATION,
            "contentTypes.Override[7].PartName",
            "/" + TYPES),
        Arguments.of(
            TYPES,
            (UnaryOperator<String>)
                xml -> xml.replace("<Types ", "<NotTypes ").replace("</Types>", "</NotTypes>"),
            WorkbookContentIssue.INVALID_CONTENT_TYPES_ROOT,
            "contentTypes",
            "/" + TYPES),
        Arguments.of(
            TYPES,
            (UnaryOperator<String>) xml -> wrapSheetType(xml),
            WorkbookContentIssue.NESTED_CONTENT_TYPE_DECLARATION,
            "contentTypes.Override[6]",
            "/" + TYPES),
        Arguments.of(
            RELS,
            (UnaryOperator<String>)
                xml -> xml.replace("Target=\"worksheets/sheet1.xml\"", "Target=\"http://[xyz\""),
            WorkbookContentIssue.INVALID_PACKAGE_RELATIONSHIP_TARGET,
            "relationships.relationship[3].Target",
            "/" + RELS),
        Arguments.of(
            RELS,
            (UnaryOperator<String>)
                xml ->
                    xml.replace(
                        "Target=\"worksheets/sheet1.xml\"",
                        "Target=\"worksheets/sheet1.xml\" TargetMode=\"Malformed\""),
            WorkbookContentIssue.INVALID_PACKAGE_RELATIONSHIP_MODE,
            "relationships.relationship[3].TargetMode",
            "/" + RELS),
        Arguments.of(
            RELS,
            (UnaryOperator<String>) xml -> repeatSheetRelationship(xml, true),
            WorkbookContentIssue.DUPLICATE_PACKAGE_RELATIONSHIP_ID,
            "relationships.relationship[4].Id",
            "/" + RELS),
        Arguments.of(
            RELS,
            (UnaryOperator<String>) xml -> repeatSheetRelationship(xml, false),
            WorkbookContentIssue.DUPLICATE_PACKAGE_RELATIONSHIP_ID,
            "relationships.relationship[4].Id",
            "/" + RELS),
        Arguments.of(
            RELS,
            (UnaryOperator<String>)
                xml ->
                    xml.replace("<Relationships ", "<Unrelated ")
                        .replace("</Relationships>", "</Unrelated>"),
            WorkbookContentIssue.INVALID_PACKAGE_RELATIONSHIP_ROOT,
            "relationships",
            "/" + RELS),
        Arguments.of(
            RELS,
            (UnaryOperator<String>) xml -> wrapSheetRelationship(xml),
            WorkbookContentIssue.NESTED_PACKAGE_RELATIONSHIP,
            "relationships.relationship[3]",
            "/" + RELS),
        Arguments.of(
            "xl/workbook.xml",
            (UnaryOperator<String>) xml -> xml.replace("</sheets>", "</sheets><sheets/>"),
            WorkbookContentIssue.INVALID_WORKBOOK_SHEET_LIST,
            "workbook.sheets",
            "/xl/workbook.xml"),
        Arguments.of(
            RELS,
            (UnaryOperator<String>)
                xml -> xml.replaceFirst("relationships/worksheet", "relationships/styles"),
            WorkbookContentIssue.INVALID_WORKBOOK_SHEET_ROLE,
            "workbook.sheets.sheet[1].r:id.type",
            "/xl/workbook.xml"));
  }

  private static String workbookEdge(String xml, UnaryOperator<String> transform) {
    var matcher = WORKBOOK_EDGE.matcher(xml);
    assertTrue(matcher.find(), xml);
    return xml.replace(matcher.group(), transform.apply(matcher.group()));
  }

  private static String repeatSheetType(String xml, boolean first) {
    var matcher = FIRST_SHEET_TYPE.matcher(xml);
    assertTrue(matcher.find(), xml);
    String original = matcher.group();
    String duplicate = original.replace("spreadsheetml.worksheet+xml", "spreadsheetml.styles+xml");
    return xml.replace(original, first ? duplicate + original : original + duplicate);
  }

  private static String wrapSheetType(String xml) {
    var matcher = FIRST_SHEET_TYPE.matcher(xml);
    assertTrue(matcher.find(), xml);
    String original = matcher.group();
    return xml.replace(original, "<opaque>" + original + "</opaque>");
  }

  private static String wrapSheetRelationship(String xml) {
    var matcher = FIRST_SHEET_EDGE.matcher(xml);
    assertTrue(matcher.find(), xml);
    String original = matcher.group();
    return xml.replace(original, "<opaque>" + original + "</opaque>");
  }

  private static String repeatSheetRelationship(String xml, boolean first) {
    var matcher = FIRST_SHEET_EDGE.matcher(xml);
    assertTrue(matcher.find(), xml);
    String original = matcher.group();
    String duplicate = original.replace("worksheets/sheet1.xml", "worksheets/sheet2.xml");
    return xml.replace(original, first ? duplicate + original : original + duplicate);
  }
}
