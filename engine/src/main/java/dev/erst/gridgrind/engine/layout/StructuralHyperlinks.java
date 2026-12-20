package dev.erst.gridgrind.engine.layout;

import dev.erst.gridgrind.core.vocabulary.RangeRef;
import dev.erst.gridgrind.engine.links.DocumentHyperlinkBindings;
import java.util.ArrayList;
import java.util.List;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.formula.SheetNameFormatter;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.jspecify.annotations.Nullable;

/** Accounts for worksheet hyperlink locations, which are independent of their anchor cells. */
public final class StructuralHyperlinks {
  private StructuralHyperlinks() {}

  /**
   * Plans qualified document target rewrites without changing anchors or external relationships.
   */
  public static List<Runnable> planRename(XSSFSheet sheet, String oldName, String newName) {
    var edits = new ArrayList<Runnable>();
    for (var link : sheet.getHyperlinkList()) {
      var xml = link.getCTHyperlink();
      if (link.getType() != HyperlinkType.DOCUMENT || xml.isSetId()) continue;
      String location = xml.getLocation();
      var target = targetSheet(sheet, location, "RENAME_SHEET");
      if (target != null && target.getSheetName().equals(oldName)) {
        int bang = location.lastIndexOf('!');
        if (bang >= 0) {
          String updated =
              (location.startsWith("#") ? "#" : "")
                  + SheetNameFormatter.format(newName)
                  + location.substring(bang);
          edits.add(() -> link.setAddress(updated));
        }
      }
    }
    return edits;
  }

  /** Refuses structural edits whose document hyperlink target may require changing. */
  public static void requireUnaffected(XSSFSheet owner, XSSFSheet affected, String operation) {
    for (var link : owner.getHyperlinkList()) {
      var xml = link.getCTHyperlink();
      if (link.getType() == HyperlinkType.DOCUMENT
          && !xml.isSetId()
          && affected.equals(targetSheet(owner, xml.getLocation(), operation))) {
        throw new IllegalArgumentException(
            operation
                + " cannot preserve document hyperlink "
                + owner.getSheetName()
                + "!"
                + xml.getRef()
                + " targeting "
                + xml.getLocation()
                + ".");
      }
    }
  }

  private static @Nullable XSSFSheet targetSheet(
      XSSFSheet owner, @Nullable String location, String operation) {
    if (location == null) throw unresolved(operation, null);
    String target = location.startsWith("#") ? location.substring(1) : location;
    int bang = target.lastIndexOf('!');
    var workbook = owner.getWorkbook();
    if (bang >= 0) {
      String qualifier = DocumentHyperlinkBindings.unquoteSheet(target.substring(0, bang));
      return dev.erst.gridgrind.engine.backend.xssf.SheetCollectionAdapter.findSheet(
              workbook, qualifier)
          .orElseThrow(() -> unresolved(operation, location));
    }

    try {
      RangeRef.parse(target.replace("$", ""));
      return owner;
    } catch (IllegalArgumentException notAnAddress) {
      if (DocumentHyperlinkBindings.definedName(owner, location).isPresent()) {
        // A defined-name target follows the name's separately planned structural edit.
        return null;
      }
      var table = DocumentHyperlinkBindings.table(owner, location);
      if (table.isPresent()) {
        return dev.erst.gridgrind.engine.backend.xssf.SheetCollectionAdapter.findSheet(
                workbook, table.orElseThrow().getSheetName())
            .orElseThrow(() -> unresolved(operation, location));
      }
    }
    throw unresolved(operation, location);
  }

  private static IllegalArgumentException unresolved(String operation, @Nullable String location) {
    return new IllegalArgumentException(
        operation + " cannot establish document hyperlink target " + location + ".");
  }
}
