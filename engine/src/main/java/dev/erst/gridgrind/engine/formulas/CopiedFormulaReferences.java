package dev.erst.gridgrind.engine.formulas;

import dev.erst.gridgrind.core.semantics.StoredIdentifier;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.stream.Collectors;
import java.util.stream.IntStream;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.SheetNameFormatter;
import org.apache.poi.ss.formula.ptg.Area3DPxg;
import org.apache.poi.ss.formula.ptg.ErrPtg;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jspecify.annotations.Nullable;

/** Rebinds local references in copied expressions and retains their structured notation. */
public final class CopiedFormulaReferences {
  private final List<String> sheets;
  private final String sourceSheet;
  private final String targetSheet;
  private final Map<String, List<String>> tableSpellings;
  private final Map<String, String> tableTargets;
  private final ReadOnlyFormulaParsing parser;

  /** Takes the original table spellings and the concrete copy targets. */
  public CopiedFormulaReferences(
      XSSFWorkbook workbook,
      String sourceSheet,
      String targetSheet,
      List<String> tableSpellings,
      Map<String, String> tableTargets) {
    this.sourceSheet = sourceSheet;
    this.targetSheet = targetSheet;
    this.sheets =
        IntStream.range(0, workbook.getNumberOfSheets())
            .mapToObj(workbook::getSheetName)
            .filter(name -> !name.equals(targetSheet))
            .toList();
    this.tableSpellings =
        tableSpellings.stream()
            .collect(Collectors.groupingBy(FormulaReferenceScanner::referenceKey));
    this.tableTargets = Map.copyOf(tableTargets);
    this.parser =
        new ReadOnlyFormulaParsing((_, _) -> null, XSSFEvaluationWorkbook.create(workbook));
  }

  /** Rewrites only the reference operands bound to the copied sheet or one of its tables. */
  public String rebind(String formula, int row) {
    var changes = new ArrayList<Replacement>();
    FormulaReferenceScanner.visitReferenceDelimiters(
        formula,
        end -> {
          var replacement =
              formula.charAt(end) == '['
                  ? tableReplacement(formula, end, row)
                  : sheetReplacement(formula, end);
          if (replacement != null) changes.add(replacement);
        });
    if (changes.isEmpty()) return formula;
    var result = new StringBuilder(formula.length());
    int last = 0;
    for (var change : changes) {
      result.append(formula, last, change.start()).append(change.text());
      last = change.end();
    }
    return result.append(formula, last, formula.length()).toString();
  }

  private @Nullable Replacement tableReplacement(String formula, int opening, int row) {
    if (tableTargets.isEmpty()) return null;
    int start = FormulaReferenceScanner.identifierStart(formula, opening);
    if (start == opening || qualified(formula, start)) return null;
    String spelling = formula.substring(start, opening);
    String key = FormulaReferenceScanner.referenceKey(spelling);
    List<String> candidates = tableSpellings.getOrDefault(key, List.of());
    if (candidates.stream().noneMatch(tableTargets::containsKey)) return null;
    String stored =
        StoredIdentifier.resolve(spelling, candidates, name -> name)
            .unique("table " + spelling + " while copying " + sourceSheet)
            .orElseThrow();
    String target = tableTargets.get(stored);
    if (target == null) return null;
    int closing = structuredEnd(formula, opening);
    verifyStructured(target + formula.substring(opening, closing + 1), row);
    return new Replacement(start, opening, target);
  }

  private void verifyStructured(String reference, int row) {
    try {
      var table = parser.getTable(reference.substring(0, reference.indexOf('[')));
      if (table == null) throw invalidReference(reference, null);
      int context = row >= 0 ? row : table.getStartRowIndex() + table.getHeaderRowCount();
      var tokens = FormulaParser.parse(reference, parser, FormulaType.CELL, -1, context);
      if (tokens.length == 1
          && ((tokens[0] instanceof Area3DPxg area && targetSheet.equals(area.getSheetName()))
              || tokens[0] instanceof ErrPtg)) return;
    } catch (FormulaParseException failure) {
      throw invalidReference(reference, failure);
    }
    throw invalidReference(reference, null);
  }

  private static int structuredEnd(String formula, int opening) {
    int depth = 1;
    int index = opening + 1;
    while (index < formula.length()) {
      char symbol = formula.charAt(index);
      switch (symbol) {
        case '\'' -> index++;
        case '[' -> depth++;
        case ']' -> {
          depth--;
          if (depth == 0) return index;
        }
        default -> {}
      }
      index++;
    }
    throw invalidReference(formula, null);
  }

  private @Nullable Replacement sheetReplacement(String formula, int bang) {
    int end = trimEnd(formula, bang);
    int start = sheetStart(formula, end);
    if (start == end || qualified(formula, start)) return null;
    String spelling = formula.substring(start, end);
    if (spelling.startsWith("'")) {
      spelling = spelling.substring(1, spelling.length() - 1).replace("''", "'");
    }
    if (!FormulaReferenceScanner.referenceKey(spelling)
        .equals(FormulaReferenceScanner.referenceKey(sourceSheet))) return null;
    String stored =
        StoredIdentifier.resolve(spelling, sheets, name -> name)
            .unique("sheet " + spelling + " while copying " + sourceSheet)
            .orElseThrow();
    return sourceSheet.equals(stored)
        ? new Replacement(start, end, SheetNameFormatter.format(targetSheet))
        : null;
  }

  private static int sheetStart(String formula, int end) {
    if (end == 0 || formula.charAt(end - 1) != '\'') {
      return FormulaReferenceScanner.identifierStart(formula, end);
    }
    int start = formula.lastIndexOf('\'', end - 2);
    while (start > 0 && formula.charAt(start - 1) == '\'') {
      start = formula.lastIndexOf('\'', start - 2);
    }
    return start < 0 ? end : start;
  }

  private static int trimEnd(String formula, int end) {
    int index = end;
    while (index > 0 && Character.isWhitespace(formula.charAt(index - 1))) index--;
    return index;
  }

  private static boolean qualified(String formula, int start) {
    int before = trimEnd(formula, start);
    if (before == 0) return false;
    return switch (formula.charAt(before - 1)) {
      case ']', '!', '#' -> true;
      default -> false;
    };
  }

  private static IllegalArgumentException invalidReference(String text, @Nullable Throwable cause) {
    return new IllegalArgumentException(
        "COPY_SHEET cannot bind structured reference " + text + ".", cause);
  }

  private record Replacement(int start, int end, String text) {}
}
