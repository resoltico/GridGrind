package dev.erst.gridgrind.engine.backend.eventread;

import dev.erst.gridgrind.core.vocabulary.ExcelSheetVisibility;
import dev.erst.gridgrind.engine.names.NamedRangeAdapter;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jspecify.annotations.Nullable;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTDefinedName;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTWorkbook;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STSheetState;

/** Workbook-scoped metadata collected once and reused by EVENT_READ commands. */
@SuppressWarnings("PMD.CommentRequired")
public record EventWorkbookMetadata(
    List<EventSheetReference> sheets,
    int activeSheetIndex,
    int namedRangeCount,
    boolean forceFormulaRecalculationOnOpen) {

  public EventWorkbookMetadata {
    sheets = List.copyOf(sheets);
  }

  public List<String> sheetNames() {
    return sheets.stream().map(EventSheetReference::name).toList();
  }

  public static EventWorkbookMetadata workbookMetadata(PackagePart workbookPart)
      throws IOException {
    var stored = XSSFWorkbook.readStoredWorkbook(workbookPart);
    CTWorkbook workbook = stored.workbook();
    List<EventSheetReference> sheets = new ArrayList<>();
    for (var sheet : workbook.getSheets().getSheetList()) {
      sheets.add(
          new EventSheetReference(
              sheet.getName(),
              visibility(sheet.isSetState() ? sheet.getState() : null),
              Objects.requireNonNull(stored.sheetBindings().get(sheet.getId()))));
    }
    return new EventWorkbookMetadata(
        sheets,
        XSSFWorkbook.resolvedActiveSheetIndex(workbook, sheets.size()),
        namedRangeCount(workbook),
        workbook.isSetCalcPr()
            && workbook.getCalcPr().isSetFullCalcOnLoad()
            && workbook.getCalcPr().getFullCalcOnLoad());
  }

  public static int namedRangeCount(CTWorkbook workbook) {
    if (!workbook.isSetDefinedNames()) {
      return 0;
    }
    int count = 0;
    for (CTDefinedName definedName : workbook.getDefinedNames().getDefinedNameList()) {
      boolean function = definedName.isSetFunction() && definedName.getFunction();
      boolean hidden = definedName.isSetHidden() && definedName.getHidden();
      if (NamedRangeAdapter.shouldExpose(definedName.getName(), function, hidden)) {
        count++;
      }
    }
    return count;
  }

  public static ExcelSheetVisibility visibility(STSheetState.@Nullable Enum state) {
    if (state == null || state == STSheetState.VISIBLE) {
      return ExcelSheetVisibility.VISIBLE;
    }
    if (state == STSheetState.HIDDEN) {
      return ExcelSheetVisibility.HIDDEN;
    }
    return ExcelSheetVisibility.VERY_HIDDEN;
  }

  public static String activeSheetName(EventWorkbookMetadata metadata) {
    if (metadata.sheets().isEmpty()) {
      throw new IllegalStateException("workbook metadata must contain at least one sheet");
    }
    return metadata.sheets().get(Math.max(0, metadata.activeSheetIndex())).name();
  }
}
