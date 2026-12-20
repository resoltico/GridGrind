package dev.erst.gridgrind.engine.cells;

import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.RangeRef;
import dev.erst.gridgrind.engine.formulas.ArrayFormulaStructureException;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.PriorityQueue;
import java.util.TreeMap;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jspecify.annotations.Nullable;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellFormulaType;

/** Owns membership checks for declared array formula groups in the live or reopened workbook. */
public final class ArrayFormulas {
  @SuppressWarnings(
      "PMD.UseConcurrentHashMap") // The workbook and its index are execution-thread confined.
  private final Map<XSSFSheet, SheetGroups> sheets = new HashMap<>();

  /** Forgets membership when an operation changes native array ranges or removes a sheet. */
  public void invalidate(XSSFSheet sheet) {
    sheets.remove(sheet);
  }

  /** Returns the groups in worksheet order as declared by their stored masters. */
  public List<Group> groups(XSSFSheet sheet) {
    return sheetGroups(sheet).groups();
  }

  /** Finds an array group by its declared geometry, including coordinates with no cell record. */
  public @Nullable Group containing(XSSFSheet sheet, CellAddress address) {
    return groups(sheet).stream()
        .filter(group -> group.range().contains(address))
        .findFirst()
        .orElse(null);
  }

  /** Checks an entire write range before creating native cell records. */
  public List<Group> overlapping(XSSFSheet sheet, RangeRef range) {
    return groups(sheet).stream().filter(group -> group.range().intersects(range)).toList();
  }

  /** Rejects a missing array member before a cell observation can treat it as blank. */
  public void requireMemberPresent(XSSFSheet sheet, CellAddress address) {
    var group = containing(sheet, address);
    if (group != null) {
      throw group.missingMember(address);
    }
  }

  /** Validates every declared array that can participate in workbook calculation. */
  public void requireComplete(XSSFWorkbook workbook) {
    for (var candidate : workbook) {
      requireComplete((XSSFSheet) candidate);
    }
  }

  /** Validates the array population before reports count formula cells. */
  public void requireComplete(XSSFSheet sheet) {
    var state = sheetGroups(sheet);
    if (state.complete) return;
    state.groups().forEach(Group::requireComplete);
    state.complete = true;
  }

  private SheetGroups sheetGroups(XSSFSheet sheet) {
    return sheets.computeIfAbsent(sheet, ArrayFormulas::readGroups);
  }

  private static SheetGroups readGroups(XSSFSheet sheet) {
    var groups = new ArrayList<Group>();
    for (var row : sheet) {
      for (var candidate : row) {
        var master = (XSSFCell) candidate;
        var formula = master.getCTCell().getF();
        if (formula != null && formula.getT() == STCellFormulaType.ARRAY) {
          groups.add(Group.read(master));
        }
      }
    }
    requireDisjoint(groups);
    return new SheetGroups(List.copyOf(groups));
  }

  private static void requireDisjoint(List<Group> groups) {
    // At each starting row, the active rectangles must have disjoint column intervals.
    var ordered =
        groups.stream().sorted(Comparator.comparingInt(g -> g.range().firstRow())).toList();
    var ending = new PriorityQueue<Group>(Comparator.comparingInt(g -> g.range().lastRow()));
    var active = new TreeMap<Integer, Group>();
    for (var group : ordered) {
      var range = group.range();
      while (!ending.isEmpty() && ending.element().range().lastRow() < range.firstRow()) {
        active.remove(ending.remove().range().firstColumn());
      }
      var earlier = active.floorEntry(range.firstColumn());
      var later = active.ceilingEntry(range.firstColumn());
      if ((earlier != null && earlier.getValue().range().lastColumn() >= range.firstColumn())
          || (later != null && later.getKey() <= range.lastColumn())) {
        throw invalid(group.master(), "array ranges overlap");
      }
      active.put(range.firstColumn(), group);
      ending.add(group);
    }
  }

  private static ArrayFormulaStructureException invalid(XSSFCell master, String detail) {
    return new ArrayFormulaStructureException(
        master.getSheet().getSheetName(),
        master.getAddress().formatAsString(),
        masterFormula(master),
        "Unsupported array formula at "
            + master.getSheet().getSheetName()
            + "!"
            + master.getAddress()
            + " because "
            + detail
            + ".",
        false);
  }

  private static String masterFormula(XSSFCell master) {
    return Objects.requireNonNullElse(master.getCTCell().getF().getStringValue(), "");
  }

  /** Keeps one sheet's declarations and completed coverage check until the topology changes. */
  private static final class SheetGroups {
    private final List<Group> groups;
    private boolean complete;

    SheetGroups(List<Group> groups) {
      this.groups = groups;
    }

    List<Group> groups() {
      return groups;
    }
  }

  /** A declared array range and the physical formula cell at its top left. */
  public record Group(RangeRef range, XSSFCell master) {
    static Group read(XSSFCell master) {
      var formula = master.getCTCell().getF();
      String text = formula.getRef();
      var ref =
          dev.erst.gridgrind.engine.poi.SheetStructure.parseOptionalRange(text == null ? "" : text);
      if (ref.isEmpty() || masterFormula(master).isBlank()) {
        throw invalid(master, "the array range or master expression is missing or invalid");
      }
      var range = ref.orElseThrow();
      if (range.firstRow() != master.getRowIndex()
          || range.firstColumn() != master.getColumnIndex()) {
        throw invalid(master, "the array master is outside its declared top-left cell");
      }
      return new Group(range, master);
    }

    /** Verifies physical members without allocating any cells in the declared rectangle. */
    public void requireComplete() {
      // The first missing record ends inspection. Disjoint groups cannot collectively visit
      // more coordinates than the physical population plus the first missing record.
      for (int row = range.firstRow(); row <= range.lastRow(); row++) {
        var nativeRow = master.getSheet().getRow(row);
        for (int column = range.firstColumn(); column <= range.lastColumn(); column++) {
          var member =
              nativeRow == null
                  ? null
                  : nativeRow.getCell(column, Row.MissingCellPolicy.RETURN_NULL_AND_BLANK);
          if (member == null) {
            throw missingMemberAt(row, column);
          }
          if ((row != range.firstRow() || column != range.firstColumn())
              && member.getCTCell().isSetF()) {
            throw conflictingMemberAt(row, column);
          }
        }
      }
    }

    private ArrayFormulaStructureException missingMemberAt(int row, int column) {
      return missingMember(new CellAddress(row, column));
    }

    private ArrayFormulaStructureException conflictingMemberAt(int row, int column) {
      return memberFailure(
          new CellAddress(row, column), "the declared follower has its own formula", false);
    }

    private ArrayFormulaStructureException missingMember(CellAddress address) {
      return memberFailure(address, "the declared member has no cell record", true);
    }

    private ArrayFormulaStructureException memberFailure(
        CellAddress address, String detail, boolean missingMember) {
      return new ArrayFormulaStructureException(
          master.getSheet().getSheetName(),
          master.getAddress().formatAsString(),
          masterFormula(master),
          "Cannot establish array "
              + master.getSheet().getSheetName()
              + "!"
              + range.value()
              + " at "
              + address.value()
              + " because "
              + detail
              + ".",
          missingMember);
    }
  }
}
