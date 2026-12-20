package dev.erst.gridgrind.engine.backend.eventread;

import dev.erst.gridgrind.core.model.protection.SheetProtectionReport;
import dev.erst.gridgrind.core.problem.WorkbookContentIssue;
import dev.erst.gridgrind.core.problem.WorkbookContentLocation;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException;
import dev.erst.gridgrind.engine.protection.ProtectionAdapter;
import java.util.Arrays;
import java.util.List;
import java.util.Optional;
import javax.xml.namespace.QName;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFRelation;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFSheet.StoredCoordinateCursor;
import org.apache.xmlbeans.SchemaProperty;
import org.apache.xmlbeans.SchemaType;
import org.apache.xmlbeans.impl.values.XmlValueOutOfRangeException;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTSheetProtection;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTWorksheet;
import org.xml.sax.Attributes;
import org.xml.sax.helpers.DefaultHandler;

/** Extracts worksheet metadata along the core OOXML paths with constant worksheet state. */
@SuppressWarnings("PMD.CommentRequired")
public final class EventSheetSummaryHandler extends DefaultHandler {
  private static final List<QName> PROTECTION_FLAGS =
      Arrays.stream(CTSheetProtection.type.getAttributeProperties())
          .filter(property -> property.getType().getBuiltinTypeCode() == SchemaType.BTC_BOOLEAN)
          .map(SchemaProperty::getName)
          .toList();

  private final String partName;
  private final StoredCoordinateCursor rows = new StoredCoordinateCursor();
  private final StoredCoordinateCursor rowColumns = new StoredCoordinateCursor();
  private int physicalRowCount;
  private int lastColumnIndex = -1;
  private boolean selected;
  private SheetProtectionReport protection = new SheetProtectionReport.Unprotected();
  private int depth;
  private boolean seenSheetData;
  private Container container = Container.OTHER;
  private boolean row;

  public EventSheetSummaryHandler(String partName) {
    this.partName = partName;
  }

  private enum Container {
    DATA,
    COLUMNS,
    VIEWS,
    OTHER
  }

  @Override
  public void startElement(String uri, String name, String qualified, Attributes attributes) {
    depth++;
    if (depth == 1) {
      if (!XSSFSheet.isWorksheetRoot(uri, name)) {
        throw WorkbookContentRefusalException.scannedField(
            WorkbookContentIssue.INVALID_WORKSHEET_ROOT, partName, "worksheet", null);
      }
      return;
    }
    if (!XSSFRelation.NS_SPREADSHEETML.equals(uri)) return;

    switch (depth) {
      case 2 -> startWorksheetChild(name, attributes);
      case 3 -> startContainerChild(name, attributes);
      case 4 -> {
        if (row && "c".equals(name)) handleCell(attributes);
      }
      default -> {}
    }
  }

  private void startWorksheetChild(String name, Attributes attributes) {
    container =
        switch (name) {
          case "sheetData" -> Container.DATA;
          case "cols" -> Container.COLUMNS;
          case "sheetViews" -> Container.VIEWS;
          default -> Container.OTHER;
        };
    if (container == Container.DATA) {
      if (seenSheetData) throw sheetDataRefusal();
      seenSheetData = true;
    }
    if ("sheetProtection".equals(name)) protection = sheetProtection(attributes);
  }

  private void startContainerChild(String name, Attributes attributes) {
    switch (container) {
      case DATA -> {
        row = "row".equals(name);
        if (row) handleRow(attributes);
      }
      case COLUMNS -> {
        if ("col".equals(name)) handleColumn(attributes);
      }
      case VIEWS -> {
        if ("sheetView".equals(name)) {
          // The native default is the last stored worksheet view.
          String value = attributes.getValue("", "tabSelected");
          selected = value != null && ("1".equals(value.strip()) || "true".equals(value.strip()));
        }
      }
      case OTHER -> {}
    }
  }

  @Override
  public void endElement(String uri, String name, String qualified) {
    if (depth == 3) row = false;
    if (depth == 2) container = Container.OTHER;
    depth--;
  }

  private void handleRow(Attributes attributes) {
    String rowRef = attributes.getValue("", "r");
    rows.include(rowRef == null ? rows.nextIndex() : indexAttribute(rowRef, "worksheet.row.r"));
    rowColumns.clear();
    physicalRowCount++;
  }

  private void handleCell(Attributes attributes) {
    String cellRef = attributes.getValue("", "r");
    if (cellRef != null && cellRef.isBlank()) return;
    int index = cellRef == null ? rowColumns.nextIndex() : new CellReference(cellRef).getCol();
    rowColumns.include(index);
    lastColumnIndex = Math.max(lastColumnIndex, index);
  }

  private void handleColumn(Attributes attributes) {
    String max = attributes.getValue("", "max");
    if (max == null || max.isBlank()) return;
    lastColumnIndex = Math.max(lastColumnIndex, indexAttribute(max, "worksheet.col.max"));
  }

  private static int indexAttribute(String value, String field) {
    try {
      return Integer.parseInt(value.strip()) - 1;
    } catch (NumberFormatException malformed) {
      throw invalidValue(field, malformed);
    }
  }

  private static SheetProtectionReport sheetProtection(Attributes attributes) {
    // Use just one typed element so both readers get the same OOXML defaults.
    var protection = CTWorksheet.Factory.newInstance().addNewSheetProtection();
    try (var cursor = protection.newCursor()) {
      for (QName flag : PROTECTION_FLAGS) {
        String value = attributes.getValue(flag.getNamespaceURI(), flag.getLocalPart());
        if (value != null) cursor.setAttributeText(flag, value);
      }
    }
    try {
      return ProtectionAdapter.snapshotStoredSheet(protection);
    } catch (XmlValueOutOfRangeException malformed) {
      throw invalidValue("worksheet.sheetProtection", malformed);
    }
  }

  private static WorkbookContentRefusalException invalidValue(
      String field, RuntimeException cause) {
    return new WorkbookContentRefusalException(
        WorkbookContentIssue.INVALID_NATIVE_VALUE,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.empty(),
                Optional.of(field),
                Optional.empty(),
                Optional.empty())),
        cause);
  }

  private WorkbookContentRefusalException sheetDataRefusal() {
    return WorkbookContentRefusalException.scannedField(
        WorkbookContentIssue.INVALID_WORKSHEET_DATA, partName, "worksheet.sheetData", null);
  }

  public EventSheetSummary summary() {
    if (!seenSheetData) throw sheetDataRefusal();
    return new EventSheetSummary(
        selected, protection, physicalRowCount, rows.lastIndex(), lastColumnIndex);
  }
}
