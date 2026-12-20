package dev.erst.gridgrind.engine.formulas;

import dev.erst.gridgrind.core.semantics.StoredIdentifier;
import dev.erst.gridgrind.engine.backend.xssf.SheetCollectionAdapter;
import java.util.ArrayDeque;
import java.util.HashSet;
import java.util.Iterator;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.stream.Collectors;
import java.util.stream.IntStream;
import org.apache.poi.ss.formula.EvaluationName;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaParsingWorkbook;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.Area3DPxg;
import org.apache.poi.ss.formula.ptg.ErrPtg;
import org.apache.poi.ss.formula.ptg.NamePtg;
import org.apache.poi.ss.formula.ptg.NameXPxg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.Pxg;
import org.apache.poi.ss.formula.ptg.Pxg3D;
import org.apache.poi.ss.formula.ptg.Ref3DPxg;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jspecify.annotations.Nullable;

/** Binds formula references against the current workbook without registering native symbols. */
public final class FormulaReferences {
  /** Describes how completely the formula references could be checked. */
  public enum Status {
    BOUND,
    BROKEN,
    UNASSESSED
  }

  public record Inspection(Status status, Set<Name> names, boolean parsed) {}

  private final XSSFWorkbook workbook;
  private final FormulaParsingWorkbook parser;
  private final List<? extends Name> definitions;
  private final Map<NameKey, List<IndexedName>> byScope;

  /** Takes a binding view of the current workbook for one preflight or health inspection. */
  public FormulaReferences(XSSFWorkbook workbook) {
    this.workbook = workbook;
    definitions = List.copyOf(workbook.getAllNames());
    byScope =
        IntStream.range(0, definitions.size())
            .mapToObj(index -> new IndexedName(definitions.get(index), index))
            .collect(Collectors.groupingBy(IndexedName::key));
    var nativeWorkbook = XSSFEvaluationWorkbook.create(workbook);
    parser =
        new ReadOnlyFormulaParsing(
            (name, scope) -> evaluationName(nativeWorkbook, name, scope), nativeWorkbook);
  }

  /** Resolves local names and checks reference tokens without evaluating the formula. */
  public Inspection inspect(String formula, FormulaType type, int scope, int row) {
    String expression = formula.strip();
    if (expression.startsWith("=")) expression = expression.substring(1).strip();
    Ptg[] tokens;
    try {
      tokens = FormulaParser.parse(expression, parser, type, scope, row);
    } catch (FormulaParseException failure) {
      // POI exposes missing bare names and tables as message-only parse errors.
      String detail = failure.getMessage();
      boolean broken =
          FormulaReferenceScanner.hasReferenceError(expression)
              || (detail != null
                  && (detail.startsWith("Specified named range '")
                      || detail.startsWith("Illegal table name: '")));
      return new Inspection(broken ? Status.BROKEN : Status.UNASSESSED, Set.of(), false);
    } catch (AmbiguousName failure) {
      return new Inspection(Status.UNASSESSED, Set.of(), false);
    }

    var names = new LinkedHashSet<Name>();
    boolean broken = false;
    boolean unassessed =
        FormulaReferenceScanner.firstHazard(expression, Set.of(), true)
            == FormulaReferenceScanner.Hazard.DYNAMIC;
    for (Ptg token : tokens) {
      switch (token) {
        case Pxg reference when reference.getExternalWorkbookNumber() > 0 -> unassessed = true;
        case NamePtg index -> names.add(definitions.get(index.getIndex()));
        case NameXPxg name when name.getExternalWorkbookNumber() < 1 -> {
          if (name.getSheetName() == null) {
            unassessed = true; // An unsupported or unregistered function.
          } else {
            var binding = findExplicitName(name.getSheetName(), name.getNameName());
            if (binding instanceof StoredIdentifier.Resolved<IndexedName> resolved) {
              names.add(resolved.target().name());
            } else if (binding instanceof StoredIdentifier.Missing<IndexedName>) {
              broken = true;
            } else {
              return new Inspection(Status.UNASSESSED, Set.copyOf(names), false);
            }
          }
        }
        case ErrPtg error when error.getErrorCode() == ErrPtg.REF_INVALID.getErrorCode() ->
            broken = true;
        case Ref3DPxg ref when ref.getExternalWorkbookNumber() < 1 ->
            broken |= unknownSheet(ref.getSheetName()) || unknownSheet(ref.getLastSheetName());
        case Area3DPxg ref when ref.getExternalWorkbookNumber() < 1 ->
            broken |= unknownSheet(ref.getSheetName()) || unknownSheet(ref.getLastSheetName());
        default -> {}
      }
    }
    return new Inspection(
        broken ? Status.BROKEN : unassessed ? Status.UNASSESSED : Status.BOUND,
        Set.copyOf(names),
        true);
  }

  /** Checks whether a formula contains a sheet range that depends on workbook sheet order. */
  public boolean spansLocalSheets(String formula, FormulaType type, int scope) {
    try {
      for (Ptg token : FormulaParser.parse(formula, parser, type, scope)) {
        if (token instanceof Pxg3D range
            && token instanceof Pxg reference
            && reference.getExternalWorkbookNumber() < 1
            && range.getLastSheetName() != null) {
          return true;
        }
      }
      return false;
    } catch (FormulaParseException | AmbiguousName failure) {
      throw new IllegalArgumentException(
          "Cannot establish sheet-order impact for a formula.", failure);
    }
  }

  /** Checks the formula and references carried by its reachable local definitions. */
  public Status health(String formula, int scope, int row) {
    var initial = inspect(formula, FormulaType.CELL, scope, row);
    var completed = new HashSet<Name>();
    var path = new ArrayDeque<NameVisit>();
    var active = new HashSet<Name>();
    Iterator<Name> next = initial.names().iterator();
    Status status = initial.status();
    while (status != Status.BROKEN) {
      if (!next.hasNext()) {
        if (path.isEmpty()) break;
        var finished = path.removeLast();
        active.remove(finished.name());
        completed.add(finished.name());
        next = finished.siblings();
        continue;
      }
      Name definition = next.next();
      if (completed.contains(definition)) continue;
      if (!active.add(definition)) return Status.BROKEN;
      String expression = definition.getRefersToFormula();
      if (expression == null || expression.isBlank()) return Status.BROKEN;
      var nested = inspect(expression, FormulaType.NAMEDRANGE, definition.getSheetIndex(), -1);
      if (nested.status() != Status.BOUND) status = nested.status();
      path.addLast(NameVisit.enter(definition, next));
      next = nested.names().iterator();
    }
    return status;
  }

  private record NameVisit(Name name, Iterator<Name> siblings) {
    static NameVisit enter(Name name, Iterator<Name> siblings) {
      return new NameVisit(name, siblings);
    }
  }

  private boolean unknownSheet(@Nullable String name) {
    return name != null && SheetCollectionAdapter.findSheet(workbook, name).isEmpty();
  }

  private StoredIdentifier.Resolution<IndexedName> findExplicitName(String sheetName, String name) {
    return SheetCollectionAdapter.findSheet(workbook, sheetName)
        .map(sheet -> findInScope(name, workbook.getSheetIndex(sheet)))
        .orElseGet(StoredIdentifier.Missing::new);
  }

  private @Nullable EvaluationName evaluationName(
      XSSFEvaluationWorkbook nativeWorkbook, String name, int scope) {
    var binding = scope < 0 ? findInScope(name, -1) : findInScope(name, scope);
    if (scope >= 0 && binding instanceof StoredIdentifier.Missing<IndexedName>) {
      binding = findInScope(name, -1);
    }
    return switch (binding) {
      case StoredIdentifier.Resolved<IndexedName> resolved ->
          nativeWorkbook.getName(new NamePtg(resolved.target().index()));
      case StoredIdentifier.Missing<IndexedName> _ -> null;
      case StoredIdentifier.Ambiguous<IndexedName> _ -> throw new AmbiguousName();
    };
  }

  private StoredIdentifier.Resolution<IndexedName> findInScope(String name, int scope) {
    return StoredIdentifier.resolve(
        name,
        byScope.getOrDefault(
            new NameKey(scope, FormulaReferenceScanner.referenceKey(name)), List.of()),
        entry -> entry.name().getNameName());
  }

  private record NameKey(int scope, String spelling) {}

  private record IndexedName(Name name, int index) {
    NameKey key() {
      return new NameKey(
          name.getSheetIndex(), FormulaReferenceScanner.referenceKey(name.getNameName()));
    }
  }

  /** Signals that a parsed operand has multiple candidates in its binding scope. */
  private static final class AmbiguousName extends RuntimeException {
    private static final long serialVersionUID = 1L;
  }
}
