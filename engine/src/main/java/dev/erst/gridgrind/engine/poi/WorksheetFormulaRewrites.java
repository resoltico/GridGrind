package dev.erst.gridgrind.engine.poi;

import dev.erst.gridgrind.engine.cells.StoredFormulaCache;
import java.util.ArrayList;
import java.util.List;
import java.util.function.BiFunction;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCellFormula;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCellFormulaType;

/** Applies expression rewrites to both worksheet storage and the native shared-formula view. */
public final class WorksheetFormulaRewrites {
  private WorksheetFormulaRewrites() {}

  /** Resolves all edits in one sheet before applying any of them. */
  public static List<Runnable> plan(
      XSSFSheet sheet, String operation, BiFunction<XSSFCell, String, String> rewrite) {
    var edits = new ArrayList<Runnable>();
    var candidates = new ArrayList<SharedCandidate>();
    for (var row : sheet) {
      for (var nativeCell : row) {
        var cell = (XSSFCell) nativeCell;
        var formula = cell.getCTCell().getF();
        if (formula == null || formula.getStringValue().isBlank()) continue;
        String updated = rewrite.apply(cell, formula.getStringValue());
        if (formula.getStringValue().equals(updated)) continue;
        if (formula.getT() == STCellFormulaType.SHARED) {
          candidates.add(SharedCandidate.at(cell, updated));
        } else {
          edits.add(() -> {
            formula.setStringValue(updated);
            StoredFormulaCache.clear(cell);
          });
        }
      }
    }
    if (!candidates.isEmpty()) {
      var groups = new SharedFormulaGroups(sheet, operation);
      for (var candidate : candidates) {
        var group = groups.groupFor(candidate.master());
        edits.add(() -> applyShared(group, candidate.updated()));
      }
    }
    return List.copyOf(edits);
  }

  private static void applyShared(SharedFormulaGroups.Group group, String expression) {
    CTCellFormula stored = group.master().getCTCell().getF();
    stored.setStringValue(expression);
    group.live().setStringValue(expression);
    group.cells().forEach(StoredFormulaCache::clear);
  }

  private record SharedCandidate(XSSFCell master, String updated) {
    static SharedCandidate at(XSSFCell master, String updated) {
      return new SharedCandidate(master, updated);
    }
  }
}
