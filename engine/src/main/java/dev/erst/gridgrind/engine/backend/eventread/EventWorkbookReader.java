package dev.erst.gridgrind.engine.backend.eventread;

import dev.erst.gridgrind.core.plan.InspectionIntrospectionResult;
import dev.erst.gridgrind.core.problem.WorkbookContentIssue;
import dev.erst.gridgrind.core.result.SheetSummaryReport;
import dev.erst.gridgrind.core.result.WorkbookSummary;
import dev.erst.gridgrind.engine.backend.xssf.SheetNotFoundException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookNotOpenableException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookSourceXmlRefusals;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.concurrent.ConcurrentHashMap;
import org.apache.poi.openxml4j.exceptions.NotOfficeXmlFileException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.util.XMLHelper;
import org.apache.poi.xssf.usermodel.XSSFRelation;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.xml.sax.InputSource;
import org.xml.sax.SAXException;
import org.xml.sax.XMLReader;

/** Low-memory factual workbook reader that scans OOXML parts through POI package access. */
public final class EventWorkbookReader {
  /** Executes supported introspection commands against one workbook path using the event model. */
  public List<InspectionIntrospectionResult> apply(
      Path workbookPath, Iterable<dev.erst.gridgrind.core.plan.ResolvedInspectionStep> commands)
      throws IOException {
    Objects.requireNonNull(workbookPath, "workbookPath must not be null");
    Objects.requireNonNull(commands, "commands must not be null");

    try (OPCPackage pkg = openSourcePackage(workbookPath)) {
      EventWorkbookMetadata metadata = sourceMetadata(pkg);
      Map<String, EventSheetSummary> sheetSummaries = new ConcurrentHashMap<>();
      List<InspectionIntrospectionResult> results = new ArrayList<>();
      for (dev.erst.gridgrind.core.plan.ResolvedInspectionStep command : commands) {
        Objects.requireNonNull(command, "command must not contain nulls");
        results.add(applyOne(metadata, sheetSummaries, command));
      }
      return List.copyOf(results);
    }
  }

  private static OPCPackage openSourcePackage(Path path) throws IOException {
    try {
      return OPCPackage.open(path.toFile(), PackageAccess.READ);
    } catch (NotOfficeXmlFileException
        | org.apache.poi.openxml4j.exceptions.InvalidFormatException failure) {
      throw new WorkbookNotOpenableException(path, failure);
    } catch (RuntimeException failure) {
      throw WorkbookSourceXmlRefusals.translate(failure);
    }
  }

  private static EventWorkbookMetadata sourceMetadata(OPCPackage pkg) throws IOException {
    try {
      return EventWorkbookMetadata.workbookMetadata(XSSFWorkbook.requireWorkbookPart(pkg));
    } catch (RuntimeException failure) {
      throw WorkbookSourceXmlRefusals.translate(failure);
    }
  }

  private InspectionIntrospectionResult applyOne(
      EventWorkbookMetadata metadata,
      Map<String, EventSheetSummary> sheetSummaries,
      dev.erst.gridgrind.core.plan.ResolvedInspectionStep command)
      throws IOException {
    return switch (command.query()) {
      case dev.erst.gridgrind.core.plan.WorkbookIntrospectionQuery.GetWorkbookSummary _ ->
          new dev.erst.gridgrind.core.plan.WorkbookInspectionResult.WorkbookSummaryResult(
              command.stepId(), workbookSummary(metadata, sheetSummaries));
      case dev.erst.gridgrind.core.plan.SheetIntrospectionQuery.GetSheetSummary _ ->
          new dev.erst.gridgrind.core.plan.SheetInspectionResult.SheetSummaryResult(
              command.stepId(),
              sheetSummary(
                  metadata,
                  sheetSummaries,
                  ((dev.erst.gridgrind.core.plan.SheetSelector.ByName) command.target())
                      .name()
                      .value()));
      default ->
          throw new IllegalArgumentException(
              "execution.mode.type=EVENT_READ supports GET_WORKBOOK_SUMMARY and"
                  + " GET_SHEET_SUMMARY only; unsupported read type: "
                  + command.query().queryType());
    };
  }

  private WorkbookSummary workbookSummary(
      EventWorkbookMetadata metadata, Map<String, EventSheetSummary> sheetSummaries)
      throws IOException {
    if (metadata.sheets().isEmpty()) {
      return new WorkbookSummary.Empty(
          0, List.of(), metadata.namedRangeCount(), metadata.forceFormulaRecalculationOnOpen());
    }
    List<String> selectedSheetNames = new ArrayList<>();
    for (EventSheetReference sheet : metadata.sheets()) {
      if (sheetSnapshot(sheetSummaries, sheet).selected()) {
        selectedSheetNames.add(sheet.name());
      }
    }
    if (selectedSheetNames.isEmpty()) {
      selectedSheetNames = List.of(EventWorkbookMetadata.activeSheetName(metadata));
    }
    return new WorkbookSummary.WithSheets(
        metadata.sheets().size(),
        metadata.sheetNames().stream()
            .map(dev.erst.gridgrind.core.vocabulary.SheetLabel::new)
            .toList(),
        new dev.erst.gridgrind.core.vocabulary.SheetLabel(
            EventWorkbookMetadata.activeSheetName(metadata)),
        List.copyOf(selectedSheetNames).stream()
            .map(dev.erst.gridgrind.core.vocabulary.SheetLabel::new)
            .toList(),
        metadata.namedRangeCount(),
        metadata.forceFormulaRecalculationOnOpen());
  }

  private SheetSummaryReport sheetSummary(
      EventWorkbookMetadata metadata,
      Map<String, EventSheetSummary> sheetSummaries,
      String sheetName)
      throws IOException {
    EventSheetReference sheet =
        dev.erst.gridgrind.core.semantics.StoredIdentifier.resolve(
                sheetName, metadata.sheets(), EventSheetReference::name)
            .unique("sheet " + sheetName)
            .orElseThrow(() -> new SheetNotFoundException(sheetName));
    EventSheetSummary summary = sheetSnapshot(sheetSummaries, sheet);
    return new SheetSummaryReport(
        new dev.erst.gridgrind.core.vocabulary.SheetLabel(sheet.name()),
        sheet.visibility(),
        summary.protection(),
        summary.physicalRowCount(),
        summary.lastRowIndex(),
        summary.lastColumnIndex());
  }

  private EventSheetSummary sheetSnapshot(
      Map<String, EventSheetSummary> sheetSummaries, EventSheetReference sheet) throws IOException {
    EventSheetSummary summary = sheetSummaries.get(sheet.name());
    if (summary != null) {
      return summary;
    }
    EventSheetSummary scannedSummary = scanSheet(sheet);
    sheetSummaries.put(sheet.name(), scannedSummary);
    return scannedSummary;
  }

  private static EventSheetSummary scanSheet(EventSheetReference sheet) throws IOException {
    var part = sheet.part();
    String partName = part.getPartName().getName();
    if (!XSSFRelation.WORKSHEET.getContentType().equals(part.getContentType())) {
      throw WorkbookContentRefusalException.scannedField(
          WorkbookContentIssue.UNSUPPORTED_WORKBOOK_SHEET_PART, partName, "worksheet", null);
    }
    EventSheetSummaryHandler handler = new EventSheetSummaryHandler(partName);
    try (InputStream inputStream = part.getInputStream()) {
      XMLReader xmlReader = XMLHelper.newXMLReader();
      xmlReader.setContentHandler(handler);
      xmlReader.parse(new InputSource(inputStream));
      return handler.summary();
    } catch (SAXException
        | javax.xml.parsers.ParserConfigurationException
        | RuntimeException failure) {
      throw WorkbookSourceXmlRefusals.translate(failure);
    }
  }
}
