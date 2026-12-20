package dev.erst.gridgrind.engine.layout;

import java.util.ArrayList;
import java.util.HashSet;
import java.util.List;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFHyperlink;
import org.apache.poi.xssf.usermodel.XSSFSheet;

/** Plans changes to worksheet ranges and hyperlink anchors before an axis move. */
final class StructuralAxisMetadata {
  private StructuralAxisMetadata() {}

  /** Keeps fully moved ranges and retires links in the destination outside the moved band. */
  static List<XSSFHyperlink> plan(XSSFSheet sheet, WorksheetAxisShift shift, String operation) {
    var source = new Band(shift.firstMoved(), shift.lastMoved());
    var destination =
        new Band(shift.firstMoved() + shift.delta(), shift.lastMoved() + shift.delta());
    for (var merge : sheet.getMergedRegions()) {
      overwritten(merge, shift.axis(), source, destination, operation, "merged range");
    }

    var displaced = new ArrayList<XSSFHyperlink>();
    var anchors = new HashSet<String>();
    for (var link : sheet.getHyperlinkList()) {
      var range = CellRangeAddress.valueOf(link.getCellRef());
      if (overwritten(range, shift.axis(), source, destination, operation, "hyperlink anchor")) {
        displaced.add(link);
      } else {
        String finalReference = movedReference(range, shift, source);
        if (!anchors.add(finalReference)) {
          throw new IllegalArgumentException(
              operation
                  + " cannot preserve duplicate hyperlink anchors at "
                  + finalReference
                  + ".");
        }
      }
    }
    return displaced;
  }

  private static String movedReference(
      CellRangeAddress range, WorksheetAxisShift shift, Band source) {
    if (!source.contains(band(range, shift.axis()))) return range.formatAsString();
    var moved = range.copy();
    switch (shift.axis()) {
      case ROW -> {
        moved.setFirstRow(range.getFirstRow() + shift.delta());
        moved.setLastRow(range.getLastRow() + shift.delta());
      }
      case COLUMN -> {
        moved.setFirstColumn(range.getFirstColumn() + shift.delta());
        moved.setLastColumn(range.getLastColumn() + shift.delta());
      }
    }
    return moved.formatAsString();
  }

  private static boolean overwritten(
      CellRangeAddress range,
      WorksheetAxisShift.Axis axis,
      Band source,
      Band destination,
      String operation,
      String feature) {
    var extent = band(range, axis);
    if (source.contains(extent)) return false;
    if (source.intersects(extent)
        || (destination.intersects(extent) && !destination.contains(extent))) {
      throw new IllegalArgumentException(
          operation
              + " cannot preserve "
              + feature
              + " "
              + range.formatAsString()
              + " across a partial worksheet shift.");
    }
    return destination.contains(extent);
  }

  private static Band band(CellRangeAddress range, WorksheetAxisShift.Axis axis) {
    return switch (axis) {
      case ROW -> new Band(range.getFirstRow(), range.getLastRow());
      case COLUMN -> new Band(range.getFirstColumn(), range.getLastColumn());
    };
  }

  /** Removes displaced anchors and only their now-unused relationships. */
  static void removeDisplacedLinks(XSSFSheet sheet, List<XSSFHyperlink> displaced) {
    if (displaced.isEmpty()) return;
    var orphaned = new HashSet<String>();
    for (var link : displaced) {
      var xml = link.getCTHyperlink();
      if (xml.isSetId()) orphaned.add(xml.getId());
      sheet.removeHyperlink(link);
    }
    for (var survivor : sheet.getHyperlinkList()) {
      orphaned.remove(survivor.getCTHyperlink().getId());
    }
    var part = sheet.getPackagePart();
    orphaned.forEach(part::removeRelationship);
  }

  private record Band(int first, int last) {
    boolean contains(Band other) {
      return first <= other.first && other.last <= last;
    }

    boolean intersects(Band other) {
      return first <= other.last && other.first <= last;
    }
  }
}
