package dev.erst.gridgrind.engine.names;

import dev.erst.gridgrind.engine.formulas.FormulaReferenceScanner;
import dev.erst.gridgrind.engine.formulas.FormulaReferences;
import java.util.ArrayDeque;
import java.util.Deque;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jspecify.annotations.Nullable;

/** Checks live formula and defined-name dependencies on a source selected for removal. */
public final class DefinedSourceImpact {
  private final FormulaReferences references;
  private final List<? extends Name> definitions;
  private final @Nullable Name removedName;
  private final Set<String> tableNames;
  private final String source;
  private final Set<Name> inspected = new HashSet<>();

  /** Tracks references to one scoped name. */
  public DefinedSourceImpact(XSSFWorkbook workbook, Name removed) {
    this(workbook, removed, removed.getNameName(), Set.of());
  }

  /** Tracks references to one workbook table. */
  public DefinedSourceImpact(XSSFWorkbook workbook, XSSFTable removed) {
    this(
        workbook,
        null,
        removed.getName(),
        Set.of(FormulaReferenceScanner.referenceKey(removed.getName())));
  }

  private DefinedSourceImpact(
      XSSFWorkbook workbook, @Nullable Name name, String source, Set<String> tables) {
    references = new FormulaReferences(workbook);
    definitions = List.copyOf(workbook.getAllNames());
    removedName = name;
    tableNames = tables;
    this.source = source;
  }

  /** Checks one live consumer's binding. Cycles terminate at their already visited names. */
  public boolean affects(Name start) {
    var pending = new ArrayDeque<Name>();
    pending.add(start);
    while (!pending.isEmpty()) {
      Name definition = pending.removeLast();
      if (definition.equals(removedName)) return true;
      if (!inspected.add(definition)) continue;
      String formula = definition.getRefersToFormula();
      if (formula == null || formula.isBlank()) continue;
      if (collectDependencies(
          formula,
          FormulaType.NAMEDRANGE,
          definition.getSheetIndex(),
          -1,
          "defined name " + definition.getNameName(),
          pending)) return true;
    }
    return false;
  }

  /** A surviving definition is itself a dependency even without a visible chart or link. */
  public void requireDefinitionsUnaffected(String removed) {
    for (Name definition : definitions) {
      if (!definition.equals(removedName) && affects(definition)) {
        throw dependency(removed, "defined name " + definition.getNameName());
      }
    }
  }

  /** Refuses removal that would break a surviving formula or leave its impact unknown. */
  public void requireFormulaUnaffected(
      String formula, FormulaType type, int scope, int row, String consumer, String removed) {
    var names = new ArrayDeque<Name>();
    if (collectDependencies(formula, type, scope, row, consumer, names)
        || names.stream().anyMatch(this::affects)) {
      throw dependency(removed, consumer);
    }
  }

  private boolean collectDependencies(
      String formula, FormulaType type, int scope, int row, String consumer, Deque<Name> names) {
    var hazard = FormulaReferenceScanner.sourceRemovalHazard(formula, tableNames, source);
    if (hazard == FormulaReferenceScanner.Hazard.TABLE) return true;
    if (hazard == FormulaReferenceScanner.Hazard.DYNAMIC) throw unresolved(consumer);
    if (removedName == null) return false;
    boolean mentionsSource =
        FormulaReferenceScanner.mentionsName(formula, removedName.getNameName());
    if (!mentionsSource && type != FormulaType.NAMEDRANGE) return false;
    var inspection = references.inspect(formula, type, scope, row);
    if (!inspection.parsed() && mentionsSource) throw unresolved(consumer);
    names.addAll(inspection.names());
    return false;
  }

  private static IllegalArgumentException unresolved(String consumer) {
    return new IllegalArgumentException(
        "Cannot establish source-removal impact for " + consumer + ".");
  }

  private static IllegalArgumentException dependency(String removed, String consumer) {
    return new IllegalArgumentException(
        "Cannot delete " + removed + " because " + consumer + " depends on it.");
  }
}
