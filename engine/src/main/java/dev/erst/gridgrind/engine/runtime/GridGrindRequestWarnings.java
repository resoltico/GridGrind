package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.plan.WorkbookStep;
import dev.erst.gridgrind.core.problem.GridGrindWarningCode;
import dev.erst.gridgrind.core.problem.RequestWarning;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;
import java.util.regex.Pattern;
import java.util.stream.IntStream;

/** Collects non-fatal request warnings that can be derived directly from one parsed request. */
final class GridGrindRequestWarnings {
  private static final String REFERENCE_BOUNDARY_TOKENS = "(,;+-*/^&=<>:";
  private static final String FORMULA_NAME_CHARACTERS = "\\p{L}\\p{M}\\p{N}_.$";
  private static final String QUOTED_SHEET_NAME = "'(?:[^']|'')*+'";
  private static final Pattern DIRECT_REFERENCE_TOKEN =
      Pattern.compile(
          "\"(?:[^\"]|\"\")*+\""
              + "|(?<!["
              + FORMULA_NAME_CHARACTERS
              + "!:\\]])"
              + "(?:(?<sheet>"
              + QUOTED_SHEET_NAME
              + "|["
              + FORMULA_NAME_CHARACTERS
              + "]++)!)?"
              + "(?<cell>\\$?[A-Za-z]{1,3}\\$?[1-9][0-9]*)"
              + "(?!["
              + FORMULA_NAME_CHARACTERS
              + "!\\[]|\\s*\\()"
              + "|"
              + QUOTED_SHEET_NAME
              + "|[\\[\\]]");

  private GridGrindRequestWarnings() {}

  static List<RequestWarning> collect(WorkbookPlan request) {
    Objects.requireNonNull(request, "request must not be null");

    List<MutationStep> mutationSteps =
        request.steps().stream()
            .filter(MutationStep.class::isInstance)
            .map(MutationStep.class::cast)
            .toList();
    Set<String> spacedSheetNames = sameRequestSpacedSheetNames(mutationSteps);
    return IntStream.range(0, request.steps().size())
        .mapToObj(stepIndex ->
            List.of(
                warningFor(request.steps().get(stepIndex), stepIndex, spacedSheetNames),
                selfReferenceWarning(request.steps().get(stepIndex), stepIndex)))
        .flatMap(List::stream)
        .flatMap(Optional::stream)
        .toList();
  }

  private static Optional<RequestWarning> selfReferenceWarning(WorkbookStep step, int stepIndex) {
    if (!(step instanceof MutationStep mutation)
        || !(mutation.target() instanceof dev.erst.gridgrind.core.plan.CellSelector.ByAddress cell)
        || !(mutation.action() instanceof CellMutationAction.SetCell set)
        || !(set.value() instanceof CellValueSpec.Formula formula)
        || !(formula.value()
            instanceof dev.erst.gridgrind.core.source.TextSourceSpec.Inline inline)) {
      return Optional.empty();
    }
    String address = cell.address().value();
    if (!directlyReferencesCell(inline.text(), cell.sheetName().value(), address)) {
      return Optional.empty();
    }
    return Optional.of(
        new RequestWarning(
            GridGrindWarningCode.DIRECT_SELF_REFERENCE,
            stepIndex,
            mutation.stepId(),
            mutation.action().actionType(),
            "Formula directly references its own cell "
                + cell.sheetName().value()
                + "!"
                + address
                + "."));
  }

  private static boolean directlyReferencesCell(String formula, String sheetName, String address) {
    var tokens = DIRECT_REFERENCE_TOKEN.matcher(formula);
    int bracketDepth = 0;
    while (tokens.find()) {
      switch (tokens.group()) {
        case "[" -> bracketDepth++;
        case "]" -> bracketDepth = Math.max(0, bracketDepth - 1);
        default -> {
          String cell = tokens.group("cell");
          if (bracketDepth == 0
              && cell != null
              && address.equalsIgnoreCase(cell.replace("$", ""))
              && referencesSheet(tokens.group("sheet"), sheetName)) {
            return true;
          }
        }
      }
    }
    return false;
  }

  private static boolean referencesSheet(
      @org.jspecify.annotations.Nullable String qualifier, String sheetName) {
    if (qualifier == null) return true;
    String name =
        qualifier.startsWith("'")
            ? qualifier.substring(1, qualifier.length() - 1).replace("''", "'")
            : qualifier;
    return sheetName.equalsIgnoreCase(name);
  }

  private static Set<String> sameRequestSpacedSheetNames(List<MutationStep> steps) {
    Set<String> sheetNames = new LinkedHashSet<>();
    for (MutationStep step : steps) {
      switch (step.action()) {
        case WorkbookMutationAction.EnsureSheet _ -> {
          if (step.target() instanceof dev.erst.gridgrind.core.plan.SheetSelector.ByName sheet) {
            addIfSpaced(sheetNames, sheet.name().value());
          }
        }
        case WorkbookMutationAction.RenameSheet renameSheet ->
            addIfSpaced(sheetNames, renameSheet.newSheetName().value());
        case WorkbookMutationAction.CopySheet copySheet ->
            addIfSpaced(sheetNames, copySheet.newSheetName().value());
        default -> {}
      }
    }
    return sheetNames;
  }

  private static void addIfSpaced(Set<String> sheetNames, String sheetName) {
    if (sheetName.indexOf(' ') >= 0) {
      sheetNames.add(sheetName);
    }
  }

  private static void collectOffendingSheetNames(
      MutationStep step, Set<String> spacedSheetNames, Set<String> offendingSheetNames) {
    switch (step.action()) {
      case CellMutationAction.SetCell setCell ->
          collectFromCellInput(setCell.value(), spacedSheetNames, offendingSheetNames);
      case CellMutationAction.SetRange setRange -> {
        for (List<CellValueSpec> row : setRange.rows().toCellInputRows()) {
          for (CellValueSpec cellInput : row) {
            collectFromCellInput(cellInput, spacedSheetNames, offendingSheetNames);
          }
        }
      }
      case CellMutationAction.AppendRow appendRow -> {
        for (CellValueSpec cellInput : appendRow.values().toCellInputs()) {
          collectFromCellInput(cellInput, spacedSheetNames, offendingSheetNames);
        }
      }
      default -> {}
    }
  }

  private static Optional<RequestWarning> warningFor(
      WorkbookStep step, int stepIndex, Set<String> spacedSheetNames) {
    if (!(step instanceof MutationStep mutationStep)) {
      return Optional.empty();
    }
    Set<String> offendingSheetNames = new LinkedHashSet<>();
    collectOffendingSheetNames(mutationStep, spacedSheetNames, offendingSheetNames);
    if (offendingSheetNames.isEmpty()) {
      return Optional.empty();
    }
    return Optional.of(
        new RequestWarning(
            GridGrindWarningCode.UNQUOTED_SHEET_NAME_IN_FORMULA,
            stepIndex,
            mutationStep.stepId(),
            mutationStep.action().actionType(),
            "Formula references same-request sheet names with spaces without single quotes: "
                + String.join(", ", offendingSheetNames)
                + ". Use 'Sheet Name'!A1 syntax."));
  }

  private static void collectFromCellInput(
      CellValueSpec input, Set<String> spacedSheetNames, Set<String> offendingSheetNames) {
    if (!(input instanceof CellValueSpec.Formula formula)) {
      return;
    }
    if (!(formula.value() instanceof dev.erst.gridgrind.core.source.TextSourceSpec.Inline inline)) {
      return;
    }
    String formulaText = inline.text();
    String maskedFormula = maskDoubleQuotedStrings(formulaText);
    for (String sheetName : spacedSheetNames) {
      if (containsUnquotedSheetReference(maskedFormula, sheetName)) {
        offendingSheetNames.add(sheetName);
      }
    }
  }

  private static boolean containsUnquotedSheetReference(String maskedFormula, String sheetName) {
    String token = sheetName + "!";
    int fromIndex = 0;
    while (true) {
      int matchIndex = maskedFormula.indexOf(token, fromIndex);
      if (matchIndex < 0) {
        return false;
      }
      int nextIndex = matchIndex + token.length();
      if (hasReferenceBoundaryBefore(maskedFormula, matchIndex)
          && hasCellReferenceStartAfter(maskedFormula, nextIndex)) {
        return true;
      }
      fromIndex = matchIndex + 1;
    }
  }

  private static boolean hasReferenceBoundaryBefore(String formula, int index) {
    return index == 0 || REFERENCE_BOUNDARY_TOKENS.indexOf(formula.charAt(index - 1)) >= 0;
  }

  private static boolean hasCellReferenceStartAfter(String formula, int index) {
    if (index >= formula.length()) {
      return false;
    }
    char current = formula.charAt(index);
    return current == '$' || Character.isLetter(current);
  }

  private static String maskDoubleQuotedStrings(String formula) {
    StringBuilder masked = new StringBuilder(formula.length());
    boolean insideString = false;
    int index = 0;
    while (index < formula.length()) {
      char current = formula.charAt(index);
      if (current == '"') {
        masked.append(current);
        if (insideString && index + 1 < formula.length() && formula.charAt(index + 1) == '"') {
          masked.append('"');
          index++;
        } else {
          insideString = !insideString;
        }
      } else {
        masked.append(insideString ? ' ' : current);
      }
      index++;
    }
    return masked.toString();
  }
}
