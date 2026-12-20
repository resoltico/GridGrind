package dev.erst.gridgrind.engine.poi;

import dev.erst.gridgrind.core.problem.WorkbookContentIssue;
import dev.erst.gridgrind.core.problem.WorkbookContentLocation;
import dev.erst.gridgrind.core.vocabulary.SheetLabel;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Optional;
import java.util.stream.Collectors;
import java.util.stream.StreamSupport;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.jspecify.annotations.Nullable;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCellFormula;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellFormulaType;

/** Checks the physical members, stored master and live POI master of worksheet shared formulas. */
public final class SharedFormulaGroups {
  private final XSSFSheet sheet;
  private final @Nullable String operation;
  private final Map<Long, List<XSSFCell>> members;

  /** Indexes physical shared cells without walking the rectangle declared by a formula master. */
  public SharedFormulaGroups(XSSFSheet sheet, @Nullable String operation) {
    this.sheet = sheet;
    this.operation = operation;
    this.members =
        StreamSupport.stream(sheet.spliterator(), false)
            .flatMap(row -> StreamSupport.stream(row.spliterator(), false))
            .map(XSSFCell.class::cast)
            .filter(SharedFormulaGroups::hasSharedFormula)
            .collect(
                Collectors.groupingBy(
                    cell -> index(cell.getCTCell().getF()),
                    LinkedHashMap::new,
                    Collectors.toList()));
  }

  /** Checks the stored XSSF identities before an opened workbook can supply formula results. */
  public static void requireWorkbookIdentity(Workbook workbook) {
    for (int index = 0; index < workbook.getNumberOfSheets(); index++) {
      if (workbook.getSheetAt(index) instanceof XSSFSheet sheet) requireSheetIdentity(sheet);
    }
  }

  private static void requireSheetIdentity(XSSFSheet sheet) {
    var groups = new SharedFormulaGroups(sheet, null);
    groups.members.keySet().forEach(groups::checkedGroup);
  }

  private static boolean hasSharedFormula(XSSFCell cell) {
    return isShared(cell.getCTCell().getF());
  }

  private static boolean isShared(@Nullable CTCellFormula formula) {
    return formula != null && formula.getT() == STCellFormulaType.SHARED;
  }

  /** Validates every group, for operations that copy or move the original group representation. */
  public List<Group> groups() {
    return members.keySet().stream().map(this::checkedGroup).toList();
  }

  /** Returns a checked group when a stored shared master is about to be rewritten. */
  public Group groupFor(XSSFCell master) {
    var group = checkedGroup(index(master.getCTCell().getF()));
    if (!master.getAddress().equals(group.master().getAddress())) {
      throw refusal(master, WorkbookContentIssue.SHARED_FORMULA_MEMBER, "ref");
    }
    return group;
  }

  private Group checkedGroup(long index) {
    var cells = members.get(index);
    if (cells == null) throw new IllegalStateException("Shared cell was not indexed.");
    if (index < 0 || index > Integer.MAX_VALUE) {
      throw refusal(cells.getFirst(), WorkbookContentIssue.SHARED_FORMULA_INDEX, "si");
    }
    var masters = cells.stream().filter(cell -> cell.getCTCell().getF().isSetRef()).toList();
    if (masters.isEmpty()) {
      throw refusal(cells.getFirst(), WorkbookContentIssue.SHARED_FORMULA_MISSING_MASTER, "si");
    }
    if (masters.size() != 1) {
      throw refusal(masters.get(1), WorkbookContentIssue.SHARED_FORMULA_DUPLICATE_MASTER, "si");
    }

    var master = masters.getFirst();
    var stored = master.getCTCell().getF();
    var live = sheet.getSharedFormula((int) index);
    if (live == null
        || !live.isSetRef()
        || stored.getStringValue().isBlank()
        || !stored.getStringValue().equals(live.getStringValue())) {
      throw refusal(master, WorkbookContentIssue.SHARED_FORMULA_MEMBER, "expression");
    }
    var range = checkedRange(master, stored);
    if (!range.isInRange(master.getRowIndex(), master.getColumnIndex())) {
      throw refusal(master, WorkbookContentIssue.SHARED_FORMULA_MEMBER, "ref");
    }
    for (var cell : cells) {
      var formula = cell.getCTCell().getF();
      if (!range.isInRange(cell.getRowIndex(), cell.getColumnIndex())) {
        throw refusal(cell, WorkbookContentIssue.SHARED_FORMULA_MEMBER, "si");
      }
      if (!cell.getAddress().equals(master.getAddress()) && !formula.getStringValue().isBlank()) {
        throw refusal(cell, WorkbookContentIssue.SHARED_FORMULA_MEMBER, "expression");
      }
    }
    return new Group(master, live, List.copyOf(cells));
  }

  private CellRangeAddress checkedRange(XSSFCell master, CTCellFormula stored) {
    var range = CellRangeAddress.valueOf(stored.getRef());
    var version = SpreadsheetVersion.EXCEL2007;
    if (range.getFirstRow() < 0
        || range.getLastRow() > version.getLastRowIndex()
        || range.getFirstColumn() < 0
        || range.getLastColumn() > version.getLastColumnIndex()) {
      throw refusal(master, WorkbookContentIssue.SHARED_FORMULA_MEMBER, "ref");
    }
    return range;
  }

  private RuntimeException refusal(XSSFCell cell, WorkbookContentIssue issue, String field) {
    String address = cell.getAddress().formatAsString();
    if (operation != null) {
      return new IllegalArgumentException(
          operation
              + " cannot establish a shared formula group at "
              + sheet.getSheetName()
              + "!"
              + address
              + ". "
              + issue.message());
    }
    String cellOwner = cell.getCTCell().isSetR() ? ".cell[" + address + "]" : "";
    return sourceRefusal(issue, "worksheet" + cellOwner + ".sharedFormula." + field);
  }

  private WorkbookContentRefusalException sourceRefusal(WorkbookContentIssue issue, String field) {
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.of(new SheetLabel(sheet.getSheetName())),
                Optional.ofNullable(sheet.getPackagePart())
                    .map(part -> part.getPartName().getName()),
                Optional.of(field),
                Optional.empty(),
                Optional.empty())),
        null);
  }

  private static long index(CTCellFormula formula) {
    return formula.isSetSi() ? formula.getSi() : -1;
  }

  /** One supported group, including POI's detached master used when resolving followers. */
  public record Group(XSSFCell master, CTCellFormula live, List<XSSFCell> cells) {}
}
