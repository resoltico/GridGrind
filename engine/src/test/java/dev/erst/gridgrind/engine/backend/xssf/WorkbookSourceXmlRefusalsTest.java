package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.*;

import com.sun.net.httpserver.HttpServer;
import dev.erst.gridgrind.core.plan.ResolvedInspectionStep;
import dev.erst.gridgrind.core.plan.WorkbookIntrospectionQuery;
import dev.erst.gridgrind.core.plan.WorkbookSelector;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces;
import dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces;
import dev.erst.gridgrind.core.problem.WorkbookContentIssue;
import dev.erst.gridgrind.core.vocabulary.StepId;
import dev.erst.gridgrind.engine.backend.eventread.EventWorkbookReader;
import dev.erst.gridgrind.testing.TestCleanup;
import java.io.IOException;
import java.net.InetSocketAddress;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Map;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.stream.Stream;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import javax.xml.parsers.ParserConfigurationException;
import org.apache.commons.compress.archivers.zip.ZipArchiveEntry;
import org.apache.commons.compress.archivers.zip.ZipArchiveOutputStream;
import org.apache.poi.ooxml.POIXMLException;
import org.apache.poi.util.RecordFormatException;
import org.apache.xmlbeans.XmlException;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.MethodSource;
import org.junit.jupiter.params.provider.ValueSource;
import org.xml.sax.SAXParseException;

/** Source XML policy is exercised with independent package bytes and an owned access canary. */
class WorkbookSourceXmlRefusalsTest {
  @TempDir Path root;
  private static final String SHEET =
      "<worksheet"
          + " xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row"
          + " r=\"1\"><c r=\"A1\""
          + " t=\"inlineStr\"><is><t>safe</t></is></c></row></sheetData></worksheet>";

  @Test
  void qualifiedNativeWrappersRefuseSafelyAndKeepInitializationAndIoDistinct() throws IOException {
    var syntax = new SAXParseException("synthetic-private-parser-text", null, null, 1, 31);
    var wrapper = new POIXMLException(new XmlException(syntax));
    var refusal =
        assertInstanceOf(
            WorkbookContentRefusalException.class, WorkbookSourceXmlRefusals.translate(wrapper));
    assertEquals(WorkbookContentIssue.XML_SOURCE_REFUSED, refusal.issue());
    assertEquals(31, refusal.location().orElseThrow().column().orElseThrow());
    assertFalse(refusal.getMessage().contains("synthetic-private"));
    assertSame(wrapper, refusal.getCause());
    var io = new IOException("synthetic disk fault");
    assertSame(
        io,
        assertThrows(
            IOException.class, () -> WorkbookSourceXmlRefusals.translate(new XmlException(io))));
    for (Exception unknown :
        List.of(
            new IllegalArgumentException("unknown definition"),
            new IllegalArgumentException("A stored formula group has a malformed range."),
            new IllegalArgumentException("A stored worksheet coordinate is invalid or ambiguous."),
            new IllegalStateException("unknown provider"),
            new XmlException(new ParserConfigurationException("factory unavailable")))) {
      var internal =
          assertInstanceOf(
              UnexpectedNativeContentException.class, WorkbookSourceXmlRefusals.translate(unknown));
      assertSame(unknown, internal.getCause());
    }
  }

  @Test
  void recognizedWrappersPreserveFatalIdentityWithoutTraversingUnknownWrappers() {
    var fatal = new AssertionError("synthetic fatal");
    assertSame(
        fatal,
        assertThrows(
            AssertionError.class,
            () ->
                WorkbookSourceXmlRefusals.translate(new POIXMLException(new XmlException(fatal)))));
    var parse = new SAXParseException("synthetic parser wrapper", null, null, 1, 1);
    parse.initCause(fatal);
    assertSame(
        fatal,
        assertThrows(
            AssertionError.class,
            () -> WorkbookSourceXmlRefusals.translate(new XmlException(parse))));
    var unknown = new IllegalStateException("unknown wrapper", fatal);
    assertInstanceOf(
        UnexpectedNativeContentException.class,
        assertDoesNotThrow(() -> WorkbookSourceXmlRefusals.translate(unknown)));
  }

  @ParameterizedTest
  @CsvSource({"array, A1:?", "array, A2:A1", "shared, A1:?", "shared, A2:A1"})
  void malformedFormulaRangeRetainsTheWorksheetPartAndMasterField(String type, String range)
      throws IOException {
    String markup =
        SHEET.replace(
            "<c r=\"A1\" t=\"inlineStr\"><is><t>safe</t></is></c>",
            "<c r=\"A1\"><f t=\"" + type + "\" ref=\"" + range + "\" si=\"0\">1+1</f><v>2</v></c>");
    Path input = workbook("bad-formula-" + type + ".xlsx", markup);
    var refusal =
        assertThrows(
            WorkbookContentRefusalException.class,
            () ->
                XssfWorkbooks.open(input, WorkbookTempFileFactory.rooted(root.resolve("scratch"))));

    assertEquals(WorkbookContentIssue.MALFORMED_FORMULA_RANGE, refusal.issue());
    var location = refusal.location().orElseThrow();
    assertEquals("/xl/worksheets/sheet1.xml", location.partName().orElseThrow());
    assertEquals("worksheet.cell[A1]." + type + "Formula.ref", location.fieldName().orElseThrow());
    assertFalse(refusal.getMessage().contains(range));
  }

  @ParameterizedTest
  @MethodSource("malformedSharedFormulaCells")
  void malformedSharedIdentityRefusesAtSourceOpen(
      String cells, WorkbookContentIssue issue, String field) throws IOException {
    String markup = SHEET.replace("<c r=\"A1\" t=\"inlineStr\"><is><t>safe</t></is></c>", cells);
    Path input = workbook("bad-shared-identity.xlsx", markup);
    var refusal =
        assertThrows(
            WorkbookContentRefusalException.class,
            () ->
                XssfWorkbooks.open(input, WorkbookTempFileFactory.rooted(root.resolve("scratch"))));

    assertEquals(issue, refusal.issue());
    var location = refusal.location().orElseThrow();
    assertEquals("/xl/worksheets/sheet1.xml", location.partName().orElseThrow());
    assertEquals(field, location.fieldName().orElseThrow());
  }

  private static Stream<Arguments> malformedSharedFormulaCells() {
    return Stream.of(
        Arguments.of(
            "<c r=\"A1\"><f t=\"shared\" si=\"0\" ref=\"A1\">1+1</f></c>"
                + "<c r=\"A1\"><f t=\"shared\" si=\"0\" ref=\"A1\">2+2</f></c>",
            WorkbookContentIssue.DUPLICATE_WORKSHEET_CELL,
            "worksheet.row[1].cell[A1].r"),
        Arguments.of(
            "<c r=\"A1\"><f t=\"shared\" si=\"0\" ref=\"A1\">1+1</f></c>"
                + "<c r=\"B1\"><f t=\"shared\" si=\"0\" ref=\"B1\">2+2</f></c>",
            WorkbookContentIssue.SHARED_FORMULA_DUPLICATE_MASTER,
            "worksheet.cell[B1].sharedFormula.si"),
        Arguments.of(
            "<c r=\"A1\"><f t=\"shared\" si=\"0\"/></c>",
            WorkbookContentIssue.SHARED_FORMULA_MISSING_MASTER,
            "worksheet.cell[A1].sharedFormula.si"),
        Arguments.of(
            "<c r=\"A1\"><f t=\"shared\" si=\"2147483648\" ref=\"A1\">1+1</f></c>",
            WorkbookContentIssue.SHARED_FORMULA_INDEX,
            "worksheet.cell[A1].sharedFormula.si"),
        Arguments.of(
            "<c r=\"A1\"><f t=\"shared\" si=\"0\" ref=\"A1\">1+1</f></c>"
                + "<c r=\"B1\"><f t=\"shared\" si=\"0\"/></c>",
            WorkbookContentIssue.SHARED_FORMULA_MEMBER,
            "worksheet.cell[B1].sharedFormula.si"));
  }

  @ParameterizedTest
  @MethodSource("malformedWorksheetCoordinates")
  void malformedCoordinatesRetainWorksheetPartAndField(
      String markup, WorkbookContentIssue issue, String field) throws IOException {
    Path input =
        workbook(
            "bad-coordinate.xlsx",
            SHEET.replaceFirst("(?<=<sheetData>).*?(?=</sheetData>)", markup));
    var refusal =
        assertThrows(
            WorkbookContentRefusalException.class,
            () ->
                XssfWorkbooks.open(input, WorkbookTempFileFactory.rooted(root.resolve("scratch"))));

    assertEquals(issue, refusal.issue());
    var location = refusal.location().orElseThrow();
    assertEquals("/xl/worksheets/sheet1.xml", location.partName().orElseThrow());
    assertEquals(field, location.fieldName().orElseThrow());
  }

  private static Stream<Arguments> malformedWorksheetCoordinates() {
    return Stream.of(
        Arguments.of(
            "<row/><row r=\"1\"/>",
            WorkbookContentIssue.DUPLICATE_WORKSHEET_ROW,
            "worksheet.row[1].r"),
        Arguments.of(
            "<row r=\"no\"/>", WorkbookContentIssue.INVALID_WORKSHEET_ROW, "worksheet.row.r"),
        Arguments.of(
            "<row r=\"1048577\"/>", WorkbookContentIssue.INVALID_WORKSHEET_ROW, "worksheet.row.r"),
        Arguments.of(
            "<row r=\"1\"><c/><c r=\"A1\"/></row>",
            WorkbookContentIssue.DUPLICATE_WORKSHEET_CELL,
            "worksheet.row[1].cell[A1].r"),
        Arguments.of(
            "<row r=\"1\"><c r=\"XFE1\"/></row>",
            WorkbookContentIssue.INVALID_WORKSHEET_CELL,
            "worksheet.row[1].cell.r"),
        Arguments.of(
            "<row r=\"1\"><c r=\"A2\"/></row>",
            WorkbookContentIssue.WORKSHEET_CELL_ROW_MISMATCH,
            "worksheet.row[1].cell[A2].r"));
  }

  @ParameterizedTest
  @ValueSource(
      strings = {
        "<styleSheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'/>",
        "<worksheet xmlns='urn:test:foreign'><sheetData/></worksheet>"
      })
  void wrongWorksheetRootRetainsTheStoredPartAndField(String sheetXml) throws IOException {
    Path input = workbook("wrong-sheet-root.xlsx", sheetXml);
    var refusal =
        assertThrows(
            WorkbookContentRefusalException.class,
            () ->
                XssfWorkbooks.open(input, WorkbookTempFileFactory.rooted(root.resolve("scratch"))));
    assertEquals(WorkbookContentIssue.INVALID_WORKSHEET_ROOT, refusal.issue());
    var location = refusal.location().orElseThrow();
    assertEquals("/xl/worksheets/sheet1.xml", location.partName().orElseThrow());
    assertEquals("worksheet", location.fieldName().orElseThrow());
  }

  private static Stream<String> invalidSheetDataSections() {
    return Stream.of(
        SHEET.replace("</sheetData>", "</sheetData><sheetData/>"),
        SHEET.replaceFirst("<sheetData>.*?</sheetData>", ""));
  }

  @ParameterizedTest
  @MethodSource("invalidSheetDataSections")
  void worksheetRequiresExactlyOneSheetDataSection(String markup) throws IOException {
    Path input = workbook("invalid-sheet-data.xlsx", markup);
    var refusal =
        assertThrows(
            WorkbookContentRefusalException.class,
            () ->
                XssfWorkbooks.open(input, WorkbookTempFileFactory.rooted(root.resolve("scratch"))));
    assertEquals(WorkbookContentIssue.INVALID_WORKSHEET_DATA, refusal.issue());
    var location = refusal.location().orElseThrow();
    assertEquals("/xl/worksheets/sheet1.xml", location.partName().orElseThrow());
    assertEquals("worksheet.sheetData", location.fieldName().orElseThrow());
  }

  @Test
  void shiftingAnAdjacentColumnPreservesAnImplicitCellAddressOnReopen() throws IOException {
    String markup =
        SHEET.replaceFirst(
            "(?<=<sheetData>).*?(?=</sheetData>)",
            "<row><c r=\"C1\"><v>333</v></c><c><v>777</v></c></row>");
    Path input = workbook("implicit-cell.xlsx", markup);
    Path output = root.resolve("shifted.xlsx");
    var tempFiles = WorkbookTempFileFactory.rooted(root.resolve("scratch"));
    try (var source = XssfWorkbooks.open(input, tempFiles);
        var destination = Files.newOutputStream(output)) {
      source.xssfWorkbook().getSheetAt(0).shiftColumns(2, 2, -1);
      source.xssfWorkbook().write(destination);
    }
    try (var reopened = XssfWorkbooks.open(output, tempFiles)) {
      var row = reopened.xssfWorkbook().getSheetAt(0).getRow(0);
      assertEquals(333.0, row.getCell(1).getNumericCellValue());
      assertNull(row.getCell(2));
      assertEquals(777.0, row.getCell(3).getNumericCellValue());
    }
  }

  @Test
  void knownPackageShapeAndExpansionFailuresAreDeclared() throws IOException {
    for (Exception failure :
        List.of(
            new RecordFormatException("private allocation details"),
            new POIXMLException(
                "OOXML file structure broken/invalid - core document '/xl/workbook.xml' not found."),
            new POIXMLException(new IOException("Zip bomb detected! private entry")))) {
      var refusal =
          assertInstanceOf(
              WorkbookContentRefusalException.class, WorkbookSourceXmlRefusals.translate(failure));
      assertEquals(
          dev.erst.gridgrind.core.problem.GridGrindProblemCode.WORKBOOK_NOT_OPENABLE,
          refusal.issue().problemCode());
      assertFalse(refusal.getMessage().contains("private"));
    }
    Path empty = root.resolve("empty.xlsx");
    Files.createFile(empty);
    assertThrows(
        WorkbookNotOpenableException.class,
        () -> XssfWorkbooks.open(empty, WorkbookTempFileFactory.rooted(root.resolve("scratch"))));
  }

  @Test
  void malformedPackageCorpusNeverReportsInternalFailure() throws IOException {
    checkMalformedPackageCorpus();
  }

  private void checkMalformedPackageCorpus() throws IOException {
    Path valid = workbook("corpus-valid.xlsx", SHEET);
    Path empty = Files.createFile(root.resolve("corpus-empty.xlsx"));
    Path truncated = root.resolve("corpus-truncated.xlsx");
    Files.write(truncated, java.util.Arrays.copyOf(Files.readAllBytes(valid), 12));
    Path missingCore = withoutEntry(valid, "xl/workbook.xml", "corpus-missing-core.xlsx");
    Path missingTypes = withoutEntry(valid, "[Content_Types].xml", "corpus-missing-types.xlsx");
    Path nested = root.resolve("corpus-nested.xlsx");
    try (ZipOutputStream zip = new ZipOutputStream(Files.newOutputStream(nested))) {
      zip.putNextEntry(new ZipEntry("inner.xlsx"));
      zip.write(Files.readAllBytes(valid));
      zip.closeEntry();
    }
    Path badRatio =
        workbook(
            "corpus-bad-ratio.xlsx",
            SHEET.replace("</worksheet>", " ".repeat(2_000_000) + "</worksheet>"));
    Path oversized = oversizedSheet(valid);
    Path duplicate = root.resolve("corpus-duplicate.xlsx");
    try (ZipFile source = new ZipFile(valid.toFile());
        var target = new ZipArchiveOutputStream(duplicate)) {
      var entries = source.entries();
      while (entries.hasMoreElements()) {
        copyZipEntry(source, target, entries.nextElement());
      }
      copyZipEntry(source, target, source.getEntry("xl/workbook.xml"));
    }

    for (Path source :
        List.of(
            empty, truncated, missingCore, missingTypes, nested, badRatio, oversized, duplicate)) {
      Exception failure =
          assertThrows(
              Exception.class,
              () -> {
                try (var ignored =
                    XssfWorkbooks.open(
                        source, WorkbookTempFileFactory.rooted(root.resolve("scratch")))) {
                  fail("Malformed source opened: " + source.getFileName());
                }
              });
      var problem =
          dev.erst.gridgrind.engine.api.GridGrindProblems.fromException(
              failure, openWorkbookContext(source));
      assertNotEquals(GridGrindProblemCode.INTERNAL_ERROR, problem.code(), source.toString());
      if (source.equals(missingCore)
          || source.equals(badRatio)
          || source.equals(oversized)
          || source.equals(duplicate)
          || source.equals(empty)) {
        assertEquals(GridGrindProblemCode.WORKBOOK_NOT_OPENABLE, problem.code(), source.toString());
      }
      if (source.equals(missingCore)) {
        assertTrue(problem.message().contains("must target an existing internal part"));
      }
      if (source.equals(badRatio) || source.equals(oversized)) {
        assertTrue(problem.message().contains("exceeds a native reader size"));
      }
    }
  }

  private static void copyZipEntry(ZipFile source, ZipArchiveOutputStream target, ZipEntry entry)
      throws IOException {
    target.putArchiveEntry(new ZipArchiveEntry(entry.getName()));
    try (var contents = source.getInputStream(entry)) {
      contents.transferTo(target);
    }
    target.closeArchiveEntry();
  }

  private static ProblemContext.OpenWorkbook openWorkbookContext(Path source) {
    return new ProblemContext.OpenWorkbook(
        ProblemContextRequestSurfaces.RequestShape.unknown(),
        ProblemContextWorkbookSurfaces.WorkbookReference.existingFile(source.toString()),
        java.util.Optional.empty());
  }

  private Path oversizedSheet(Path source) throws IOException {
    Path target = root.resolve("corpus-oversized.xlsx");
    byte[] spaces = new byte[8192];
    java.util.Arrays.fill(spaces, (byte) ' ');
    try (ZipInputStream input = new ZipInputStream(Files.newInputStream(source));
        ZipOutputStream output = new ZipOutputStream(Files.newOutputStream(target))) {
      ZipEntry entry = input.getNextEntry();
      while (entry != null) {
        output.putNextEntry(zipEntry(entry.getName()));
        if ("xl/worksheets/sheet1.xml".equals(entry.getName())) {
          output.write(SHEET.replace("</worksheet>", "").getBytes(StandardCharsets.UTF_8));
          for (int index = 0; index < 12_900; index++) output.write(spaces);
          output.write("</worksheet>".getBytes(StandardCharsets.UTF_8));
        } else {
          input.transferTo(output);
        }
        output.closeEntry();
        entry = input.getNextEntry();
      }
    }
    return target;
  }

  private Path withoutEntry(Path source, String removed, String name) throws IOException {
    Path target = root.resolve(name);
    try (ZipInputStream input = new ZipInputStream(Files.newInputStream(source));
        ZipOutputStream output = new ZipOutputStream(Files.newOutputStream(target))) {
      ZipEntry entry = input.getNextEntry();
      while (entry != null) {
        if (!entry.getName().equals(removed)) {
          output.putNextEntry(zipEntry(entry.getName()));
          input.transferTo(output);
          output.closeEntry();
        }
        entry = input.getNextEntry();
      }
    }
    return target;
  }

  private static ZipEntry zipEntry(String name) {
    return new ZipEntry(name);
  }

  @Test
  void nativeFullAndEventParsersNeverAccessTheDeclaredEntityCanary() throws IOException {
    AtomicInteger accesses = new AtomicInteger();
    HttpServer server =
        HttpServer.create(new InetSocketAddress(java.net.InetAddress.getLoopbackAddress(), 0), 0);
    server.createContext(
        "/canary",
        exchange -> {
          accesses.incrementAndGet();
          byte[] bytes = "synthetic canary".getBytes(StandardCharsets.UTF_8);
          exchange.sendResponseHeaders(200, bytes.length);
          try (var response = exchange.getResponseBody()) {
            response.write(bytes);
          }
        });
    server.start();
    try (TestCleanup _ = () -> server.stop(0)) {
      var canary =
          assertDoesNotThrow(() ->
              new java.net.URI(
                  "http",
                  null,
                  server.getAddress().getAddress().getHostAddress(),
                  server.getAddress().getPort(),
                  "/canary",
                  null,
                  null));
      try (var control = canary.toURL().openStream()) {
        assertEquals(
            "synthetic canary", new String(control.readAllBytes(), StandardCharsets.UTF_8));
      }
      assertEquals(1, accesses.get(), "The owned resolver canary is reachable");
      accesses.set(0);
      String doctype =
          "<!DOCTYPE worksheet [<!ENTITY forbidden SYSTEM "
              + '"'
              + canary.toASCIIString()
              + '"'
              + ">]>";
      Path source = workbook("forbidden.xlsx", doctype + SHEET.replace("safe", "&forbidden;"));
      assertThrows(
          WorkbookContentRefusalException.class,
          () -> {
            try (var ignored =
                XssfWorkbooks.open(
                    source, WorkbookTempFileFactory.rooted(root.resolve("scratch")))) {
              fail("DOCTYPE opened");
            }
          });
      var command =
          new ResolvedInspectionStep(
              new StepId("summary"),
              new WorkbookSelector.Current(),
              new WorkbookIntrospectionQuery.GetWorkbookSummary());
      assertThrows(
          WorkbookContentRefusalException.class,
          () -> new EventWorkbookReader().apply(source, List.of(command)));
      assertEquals(0, accesses.get(), "No resolver access, not merely absent text in a response");
    }
  }

  @Test
  void malformedSheetIsKnownInputWhileIndependentValidSourceStillOpens() throws IOException {
    Path malformed = workbook("malformed.xlsx", SHEET.replace("</sheetData>", "</broken>"));
    var failure =
        assertThrows(
            WorkbookContentRefusalException.class,
            () -> {
              try (var ignored =
                  XssfWorkbooks.open(
                      malformed, WorkbookTempFileFactory.rooted(root.resolve("scratch")))) {
                fail("Malformed source opened");
              }
            });
    assertEquals(WorkbookContentIssue.XML_SOURCE_REFUSED, failure.issue());
    Path valid = workbook("valid.xlsx", SHEET);
    try (var workbook =
        XssfWorkbooks.open(valid, WorkbookTempFileFactory.rooted(root.resolve("scratch")))) {
      assertEquals(List.of("Data"), workbook.sheets().sheetNames());
    }
  }

  // Each named ZIP entry needs its own immutable header.
  @SuppressWarnings("PMD.AvoidInstantiatingObjectsInLoops")
  private Path workbook(String name, String sheet) throws IOException {
    Map<String, String> entries =
        Map.of(
            "[Content_Types].xml",
                "<Types"
                    + " xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default"
                    + " Extension=\"rels\""
                    + " ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default"
                    + " Extension=\"xml\" ContentType=\"application/xml\"/><Override"
                    + " PartName=\"/xl/workbook.xml\""
                    + " ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override"
                    + " PartName=\"/xl/worksheets/sheet1.xml\""
                    + " ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>",
            "_rels/.rels",
                "<Relationships"
                    + " xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship"
                    + " Id=\"rId1\""
                    + " Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\""
                    + " Target=\"xl/workbook.xml\"/></Relationships>",
            "xl/workbook.xml",
                "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                    + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet"
                    + " name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>",
            "xl/_rels/workbook.xml.rels",
                "<Relationships"
                    + " xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship"
                    + " Id=\"rId1\""
                    + " Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\""
                    + " Target=\"worksheets/sheet1.xml\"/></Relationships>",
            "xl/worksheets/sheet1.xml", sheet);
    Path file = root.resolve(name);
    try (ZipOutputStream zip = new ZipOutputStream(Files.newOutputStream(file))) {
      for (var entry : entries.entrySet()) {
        zip.putNextEntry(new ZipEntry(entry.getKey()));
        zip.write(entry.getValue().getBytes(StandardCharsets.UTF_8));
        zip.closeEntry();
      }
    }
    return file;
  }
}
