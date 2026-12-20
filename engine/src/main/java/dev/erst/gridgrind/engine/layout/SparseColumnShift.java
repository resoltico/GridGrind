package dev.erst.gridgrind.engine.layout;

import java.util.ArrayList;
import java.util.List;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.helpers.XSSFColumnShifter;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCell;

/** Moves actual column cells separately from the worksheet-wide reference band. */
final class SparseColumnShift {
  private SparseColumnShift() {}

  static void apply(XSSFSheet sheet, WorksheetAxisShift shift) {
    for (var row : sheet) {
      moveCells(row, shift);
    }
    var references = new XSSFColumnShifter(sheet);
    var shifter = shift.formulasFor(sheet);
    references.shiftMergedRegions(shift.firstMoved(), shift.lastMoved(), shift.delta());
    references.updateNamedRanges(shifter);
    references.updateConditionalFormatting(shifter);
    references.updateHyperlinks(shifter);
    references.shiftDrawingAnchors(shift.firstMoved(), shift.lastMoved(), shift.delta());
  }

  private static void moveCells(org.apache.poi.ss.usermodel.Row row, WorksheetAxisShift shift) {
    var moves = new ArrayList<CellMove>();
    List<org.apache.poi.ss.usermodel.Cell> replaced = new ArrayList<>();
    for (var cell : row) {
      int column = cell.getColumnIndex();
      if (inBand(column, shift.firstMoved(), shift.lastMoved())) {
        moves.add(copyTo((XSSFCell) cell, column + shift.delta()));
        replaced.add(cell);
      } else if (inBand(
          column, shift.firstMoved() + shift.delta(), shift.lastMoved() + shift.delta())) {
        replaced.add(cell);
      }
    }
    replaced.forEach(row::removeCell);
    for (var move : moves) {
      var cell = (XSSFCell) row.createCell(move.column());
      cell.getCTCell().set(move.content());
    }
  }

  private static CellMove copyTo(XSSFCell cell, int column) {
    var content = (CTCell) cell.getCTCell().copy();
    content.setR(new CellReference(cell.getRowIndex(), column).formatAsString());
    return new CellMove(column, content);
  }

  private static boolean inBand(int column, int first, int last) {
    return column >= first && column <= last;
  }

  private record CellMove(int column, CTCell content) {}
}
