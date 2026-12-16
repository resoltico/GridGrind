package dev.erst.gridgrind.fuzz.support;

import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.drawing.DrawingAnchorSpec;
import dev.erst.gridgrind.core.model.drawing.DrawingMarkerSpec;
import dev.erst.gridgrind.core.model.drawing.ResolvedEmbeddedObject;
import dev.erst.gridgrind.core.model.drawing.ResolvedPicture;
import dev.erst.gridgrind.core.semantics.ExecutionConventions;
import dev.erst.gridgrind.core.source.BinaryContent;
import dev.erst.gridgrind.core.vocabulary.ExcelPictureFormat;
import dev.erst.gridgrind.core.vocabulary.SheetCopyPosition;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbooks;
import dev.erst.gridgrind.engine.poi.NativeInvocationContext;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Base64;
import java.util.Enumeration;
import java.util.Map;
import java.util.Optional;
import java.util.function.UnaryOperator;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Regression tests for persisted OOXML picture-package invariants. */
class XlsxPicturePackageInvariantSupportTest {
  @TempDir Path temporary;
  private static final byte[] PNG_PIXEL_BYTES =
      Base64.getDecoder()
          .decode(
              "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVQI12P4//8/AAX+Av7czFnnAAAAAElFTkSuQmCC");

  @Test
  void requireCanonicalPicturePackageStateAcceptsCanonicalWorkbook() throws IOException {
    Path workbookPath = workbookWithPicture("gridgrind-picture-package-canonical-");

    assertDoesNotThrow(
        () -> XlsxPicturePackageInvariantSupport.requireCanonicalPicturePackageState(workbookPath));
  }

  @Test
  void requireCanonicalPicturePackageStateRejectsMissingPictureRelationships() throws IOException {
    Path workbookPath = workbookWithPicture("gridgrind-picture-package-missing-");
    Path mutatedWorkbook =
        rewriteEntry(
            workbookPath,
            "xl/drawings/drawing1.xml",
            xml -> xml.replaceFirst("r:embed=\"[^\"]+\"", "r:embed=\"rIdMissing\""));

    IllegalStateException failure =
        assertThrows(
            IllegalStateException.class,
            () ->
                XlsxPicturePackageInvariantSupport.requireCanonicalPicturePackageState(
                    mutatedWorkbook));
    assertTrue(
        java.util.Objects.requireNonNull(failure.getMessage())
            .contains("picture refs must resolve"));
    assertTrue(java.util.Objects.requireNonNull(failure.getMessage()).contains("rIdMissing"));
  }

  @Test
  void requireCanonicalPicturePackageStateAcceptsCopiedEmbeddedObjectPreviewRelations()
      throws IOException {
    Path workbookPath =
        Files.createTempFile(temporary, "gridgrind-picture-package-embedded-copy-", ".xlsx");
    Files.deleteIfExists(workbookPath);
    try (var _ = NativeInvocationContext.enterOwned(ExecutionConventions.STANDARD);
        XssfWorkbook workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Ops");
      workbook
          .sheet("Ops")
          .drawings()
          .setEmbeddedObject(
              new ResolvedEmbeddedObject(
                  "OpsEmbed",
                  "Payload",
                  "payload.txt",
                  "payload.txt",
                  new BinaryContent("payload".getBytes(java.nio.charset.StandardCharsets.UTF_8)),
                  ExcelPictureFormat.PNG,
                  new BinaryContent(PNG_PIXEL_BYTES),
                  new DrawingAnchorSpec.TwoCell(
                      new DrawingMarkerSpec(1, 1, 0, 0),
                      new DrawingMarkerSpec(4, 6, 0, 0),
                      dev.erst.gridgrind.core.vocabulary.ExcelDrawingAnchorBehavior
                          .MOVE_AND_RESIZE)));
      workbook.sheets().copySheet("Ops", "Ops Copy", new SheetCopyPosition.AppendAtEnd());
      FuzzWorkbookIo.saveWorkbook(workbook, workbookPath);
    }

    assertDoesNotThrow(
        () -> XlsxPicturePackageInvariantSupport.requireCanonicalPicturePackageState(workbookPath));
  }

  @Test
  void requireCanonicalPicturePackageStateRejectsWorksheetPreviewRefsPointingAtDrawings()
      throws IOException {
    Path workbookPath =
        Files.createTempFile(temporary, "gridgrind-picture-package-sheet-preview-", ".xlsx");
    Files.deleteIfExists(workbookPath);
    try (var _ = NativeInvocationContext.enterOwned(ExecutionConventions.STANDARD);
        XssfWorkbook workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Ops");
      workbook
          .sheet("Ops")
          .drawings()
          .setEmbeddedObject(
              new ResolvedEmbeddedObject(
                  "OpsEmbed",
                  "Payload",
                  "payload.txt",
                  "payload.txt",
                  new BinaryContent("payload".getBytes(java.nio.charset.StandardCharsets.UTF_8)),
                  ExcelPictureFormat.PNG,
                  new BinaryContent(PNG_PIXEL_BYTES),
                  new DrawingAnchorSpec.TwoCell(
                      new DrawingMarkerSpec(1, 1, 0, 0),
                      new DrawingMarkerSpec(4, 6, 0, 0),
                      dev.erst.gridgrind.core.vocabulary.ExcelDrawingAnchorBehavior
                          .MOVE_AND_RESIZE)));
      FuzzWorkbookIo.saveWorkbook(workbook, workbookPath);
    }

    Path mutatedWorkbook =
        rewriteEntry(
            workbookPath,
            "xl/worksheets/sheet1.xml",
            XlsxPicturePackageInvariantSupportTest::retargetObjectPreviewToSheetDrawing);

    IllegalStateException failure =
        assertThrows(
            IllegalStateException.class,
            () ->
                XlsxPicturePackageInvariantSupport.requireCanonicalPicturePackageState(
                    mutatedWorkbook));
    assertTrue(
        java.util.Objects.requireNonNull(failure.getMessage())
            .contains("embedded object preview refs must target /xl/media parts"));
    assertTrue(java.util.Objects.requireNonNull(failure.getMessage()).contains("xl/drawings/"));
  }

  private Path workbookWithPicture(String prefix) throws IOException {
    Path workbookPath = Files.createTempFile(temporary, prefix, ".xlsx");
    Files.deleteIfExists(workbookPath);
    try (var _ = NativeInvocationContext.enterOwned(ExecutionConventions.STANDARD);
        XssfWorkbook workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Ops");
      workbook
          .sheet("Ops")
          .drawings()
          .setPicture(
              new ResolvedPicture(
                  "OpsPicture",
                  new BinaryContent(PNG_PIXEL_BYTES),
                  ExcelPictureFormat.PNG,
                  new DrawingAnchorSpec.TwoCell(
                      new DrawingMarkerSpec(1, 1, 0, 0),
                      new DrawingMarkerSpec(4, 6, 0, 0),
                      dev.erst.gridgrind.core.vocabulary.ExcelDrawingAnchorBehavior
                          .MOVE_AND_RESIZE),
                  Optional.of("Queue preview")));
      FuzzWorkbookIo.saveWorkbook(workbook, workbookPath);
    }
    return workbookPath;
  }

  private Path rewriteEntry(
      Path sourceWorkbook, String entryName, UnaryOperator<String> transformer) throws IOException {
    return rewriteEntries(sourceWorkbook, Map.of(entryName, transformer));
  }

  private Path rewriteEntries(Path sourceWorkbook, Map<String, UnaryOperator<String>> transformers)
      throws IOException {
    Path mutatedWorkbook =
        Files.createTempFile(temporary, "gridgrind-picture-package-mutated-", ".xlsx");
    try (ZipFile zipFile = new ZipFile(sourceWorkbook.toFile());
        ZipOutputStream outputStream =
            new ZipOutputStream(Files.newOutputStream(mutatedWorkbook))) {
      Enumeration<? extends ZipEntry> entries = zipFile.entries();
      while (entries.hasMoreElements()) {
        ZipEntry entry = entries.nextElement();
        try (InputStream inputStream = zipFile.getInputStream(entry)) {
          byte[] bytes = inputStream.readAllBytes();
          outputStream.putNextEntry(new ZipEntry(entry.getName()));
          UnaryOperator<String> transformer = transformers.get(entry.getName());
          outputStream.write(
              transformer == null
                  ? bytes
                  : transformer
                      .apply(new String(bytes, java.nio.charset.StandardCharsets.UTF_8))
                      .getBytes(java.nio.charset.StandardCharsets.UTF_8));
          outputStream.closeEntry();
        }
      }
    }
    return mutatedWorkbook;
  }

  private static String retargetObjectPreviewToSheetDrawing(String worksheetXml) {
    Matcher drawingMatcher =
        Pattern.compile("<(?:\\w+:)?drawing[^>]*\\br:id=\"([^\"]+)\"").matcher(worksheetXml);
    if (!drawingMatcher.find()) {
      throw new IllegalStateException("worksheet XML must declare a drawing relationship");
    }
    String drawingRelationId = drawingMatcher.group(1);
    Matcher objectPreviewMatcher =
        Pattern.compile("(<(?:\\w+:)?objectPr[^>]*\\br:id=\")([^\"]+)(\")").matcher(worksheetXml);
    if (!objectPreviewMatcher.find()) {
      throw new IllegalStateException(
          "worksheet XML must declare an embedded-object preview relationship");
    }
    return objectPreviewMatcher.replaceFirst("$1" + drawingRelationId + "$3");
  }
}
