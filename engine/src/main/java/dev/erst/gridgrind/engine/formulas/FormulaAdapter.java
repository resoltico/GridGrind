package dev.erst.gridgrind.engine.formulas;

import dev.erst.gridgrind.core.model.formula.CalculationReport;
import dev.erst.gridgrind.core.model.formula.FormulaCapabilityKind;
import dev.erst.gridgrind.core.model.formula.FormulaCellTarget;
import dev.erst.gridgrind.core.model.formula.FormulaMissingWorkbookPolicy;
import dev.erst.gridgrind.core.model.formula.FormulaPatternReport;
import dev.erst.gridgrind.core.model.formula.SheetFormulaSurfaceReport;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.result.AnalysisFindingReport;
import dev.erst.gridgrind.core.result.AnalysisLocationReport;
import dev.erst.gridgrind.core.vocabulary.AnalysisFindingCode;
import dev.erst.gridgrind.core.vocabulary.AnalysisSeverity;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.SheetLabel;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.engine.backend.xssf.SheetCollectionAdapter;
import dev.erst.gridgrind.engine.cells.ArrayFormulas;
import dev.erst.gridgrind.engine.cells.CellErrors;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Objects;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.FormulaError;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.jspecify.annotations.Nullable;

/** Owns workbook formula evaluation, cache writes, capabilities and stored formula facts. */
@SuppressWarnings({"PMD.ExcessiveImports", "PMD.CommentRequired"})
public final class FormulaAdapter {
  private final org.apache.poi.xssf.usermodel.XSSFWorkbook workbook;
  private final FormulaRuntime formulaRuntime;
  private final Runnable onMutation;
  private final ArrayFormulas arrays;

  public FormulaAdapter(
      org.apache.poi.xssf.usermodel.XSSFWorkbook workbook,
      FormulaRuntime formulaRuntime,
      Runnable onMutation,
      ArrayFormulas arrays) {
    this.workbook = Objects.requireNonNull(workbook, "workbook must not be null");
    this.formulaRuntime = Objects.requireNonNull(formulaRuntime, "formulaRuntime must not be null");
    this.onMutation = Objects.requireNonNull(onMutation, "onMutation must not be null");
    this.arrays = Objects.requireNonNull(arrays, "arrays must not be null");
  }

  public boolean recalculateOnOpenEnabled() {
    return workbook.getForceFormulaRecalculation();
  }

  public FormulaAdapter evaluateAll() {
    arrays.requireComplete(workbook);
    formulaRuntime.clearCachedResults();
    for (Sheet sheet : workbook) {
      for (Row row : sheet) {
        for (Cell cell : row) {
          if (cell.getCellType() == CellType.FORMULA) {
            evaluateFormulaCell(sheet.getSheetName(), cell);
          }
        }
      }
    }
    onMutation.run();
    return this;
  }

  public List<CalculationReport.FormulaCapability> assessAllCapabilities() {
    arrays.requireComplete(workbook);
    formulaRuntime.clearCachedResults();
    try {
      return formulaRuntime.reuseCachedResults(this::assessWorkbook);
    } finally {
      formulaRuntime.clearCachedResults();
    }
  }

  private List<CalculationReport.FormulaCapability> assessWorkbook() {
    List<CalculationReport.FormulaCapability> assessments = new ArrayList<>();
    for (Sheet sheet : workbook) {
      for (Row row : sheet) {
        for (Cell cell : row) {
          if (cell.getCellType() == CellType.FORMULA) {
            assessments.add(assessFormulaCell(sheet.getSheetName(), cell));
          }
        }
      }
    }
    return List.copyOf(assessments);
  }

  /** Persists results for the same native cells whose capabilities were checked. */
  public FormulaAdapter evaluatePrepared(TargetPreflight prepared) {
    Objects.requireNonNull(prepared, "prepared must not be null");
    if (!prepared.failures().isEmpty()
        || prepared.formulas().stream()
            .anyMatch(formula ->
                formula.capability()
                    != dev.erst.gridgrind.core.model.formula.FormulaCapabilityKind.EVALUABLE_NOW)) {
      throw new IllegalArgumentException(
          "The selected formulas did not pass calculation preflight.");
    }
    arrays.requireComplete(workbook);
    formulaRuntime.clearCachedResults();
    for (Cell cell : prepared.cells()) {
      evaluateFormulaCell(cell.getSheet().getSheetName(), cell);
    }
    onMutation.run();
    return this;
  }

  /** Resolves each request to a native cell once and classifies every distinct valid formula. */
  public TargetPreflight prepareTargets(List<FormulaCellTarget> targets) {
    Objects.requireNonNull(targets, "cells must not be null");
    List<Cell> cells = new ArrayList<>();
    List<CalculationReport.FormulaCapability> formulas = new ArrayList<>();
    List<CalculationReport.TargetFailure> failures = new ArrayList<>();
    var seen = java.util.Collections.newSetFromMap(new java.util.IdentityHashMap<Cell, Boolean>());
    var sheets = new java.util.HashMap<String, Sheet>();
    var incomplete = incompleteArray();
    formulaRuntime.clearCachedResults();
    try {
      for (FormulaCellTarget authored : targets) {
        Objects.requireNonNull(authored, "cells must not contain nulls");
        var sheet = resolveTargetSheet(authored, sheets, failures);
        if (sheet == null) continue;
        var row = sheet.getRow(authored.address().rowIndex());
        var cell =
            row == null
                ? null
                : row.getCell(
                    authored.address().columnIndex(), Row.MissingCellPolicy.RETURN_NULL_AND_BLANK);
        if (incomplete != null
            && (cell == null
                ? isArrayMember(sheet, authored.address())
                : cell.getCellType() == CellType.FORMULA)) {
          failures.add(
              new CalculationReport.TargetFailure(
                  targetIdentity(sheet, authored.address()),
                  GridGrindProblemCode.UNSUPPORTED_FORMULA,
                  exceptionMessage(incomplete)));
          continue;
        }
        if (cell == null || cell.getCellType() != CellType.FORMULA) {
          failures.add(invalidTarget(targetIdentity(sheet, authored.address()), cell));
          continue;
        }
        if (!seen.add(cell)) {
          failures.add(duplicateTarget(targetIdentity(sheet, authored.address())));
          continue;
        }
        cells.add(cell);
        formulas.add(assessFormulaCell(sheet.getSheetName(), cell));
      }
      return new TargetPreflight(
          List.copyOf(cells), List.copyOf(formulas), List.copyOf(failures), incomplete);
    } finally {
      formulaRuntime.clearCachedResults();
    }
  }

  private @Nullable ArrayFormulaStructureException incompleteArray() {
    try {
      arrays.requireComplete(workbook);
      return null;
    } catch (ArrayFormulaStructureException failure) {
      return failure;
    }
  }

  private boolean isArrayMember(Sheet sheet, CellAddress address) {
    try {
      return arrays.containing((org.apache.poi.xssf.usermodel.XSSFSheet) sheet, address) != null;
    } catch (ArrayFormulaStructureException failure) {
      return true;
    }
  }

  private @org.jspecify.annotations.Nullable Sheet resolveTargetSheet(
      FormulaCellTarget target,
      Map<String, Sheet> sheets,
      List<CalculationReport.TargetFailure> failures) {
    try {
      return sheets.computeIfAbsent(
          target.sheetName().value(),
          spelling -> SheetCollectionAdapter.requiredSheet(workbook, spelling));
    } catch (dev.erst.gridgrind.engine.backend.xssf.SheetNotFoundException failure) {
      failures.add(
          new CalculationReport.TargetFailure(
              target,
              GridGrindProblemCode.SHEET_NOT_FOUND,
              Objects.requireNonNullElse(
                  failure.getMessage(), "The calculation target sheet does not exist.")));
    } catch (IllegalArgumentException failure) {
      failures.add(
          new CalculationReport.TargetFailure(
              target,
              GridGrindProblemCode.INVALID_REQUEST,
              Objects.requireNonNullElse(
                  failure.getMessage(), "The calculation target sheet could not be resolved.")));
    }
    return null;
  }

  private static FormulaCellTarget targetIdentity(Sheet sheet, CellAddress address) {
    return new FormulaCellTarget(
        new dev.erst.gridgrind.core.vocabulary.SheetName(sheet.getSheetName()), address);
  }

  private static CalculationReport.TargetFailure duplicateTarget(FormulaCellTarget target) {
    return new CalculationReport.TargetFailure(
        target,
        GridGrindProblemCode.INVALID_REQUEST,
        "Duplicate resolved calculation target "
            + target.sheetName()
            + "!"
            + target.address()
            + ".");
  }

  private static CalculationReport.TargetFailure invalidTarget(
      FormulaCellTarget target, @org.jspecify.annotations.Nullable Cell cell) {
    String address = target.sheetName() + "!" + target.address();
    return cell == null
        ? new CalculationReport.TargetFailure(
            target,
            GridGrindProblemCode.CELL_NOT_FOUND,
            "Calculation target " + address + " does not exist.")
        : new CalculationReport.TargetFailure(
            target,
            GridGrindProblemCode.INVALID_REQUEST,
            "Calculation target " + address + " is not a formula cell.");
  }

  /** Concrete formula handles retained from preflight through execution. */
  public record TargetPreflight(
      List<Cell> cells,
      List<CalculationReport.FormulaCapability> formulas,
      List<CalculationReport.TargetFailure> failures,
      @Nullable ArrayFormulaStructureException arrayFailure) {}

  public FormulaAdapter clearCaches() {
    clearPersistedFormulaCaches();
    formulaRuntime.clearCachedResults();
    onMutation.run();
    return this;
  }

  public FormulaAdapter markRecalculateOnOpen() {
    workbook.setForceFormulaRecalculation(true);
    onMutation.run();
    return this;
  }

  private void evaluateFormulaCell(String sheetName, Cell cell) {
    try {
      formulaRuntime.evaluateFormulaCell(cell);
    } catch (RuntimeException exception) {
      throw FormulaExceptions.wrap(
          formulaRuntime,
          sheetName,
          new CellReference(cell.getRowIndex(), cell.getColumnIndex()).formatAsString(),
          cell.getCellFormula(),
          exception);
    }
  }

  private CalculationReport.FormulaCapability assessFormulaCell(String sheetName, Cell cell) {
    String address = new CellReference(cell.getRowIndex(), cell.getColumnIndex()).formatAsString();
    String formula = cell.getCellFormula();
    try {
      CellValue evaluated = formulaRuntime.evaluate(cell);
      if (isCircularReference(evaluated)) {
        return new CalculationReport.FormulaCapability(
            new FormulaCellTarget(new SheetName(sheetName), new CellAddress(address)),
            formula,
            FormulaCapabilityKind.UNEVALUABLE_NOW,
            java.util.Optional.of(GridGrindProblemCode.CIRCULAR_FORMULA_REFERENCE),
            java.util.Optional.of("Formula evaluation detected a circular reference."));
      }
      return new CalculationReport.FormulaCapability(
          new FormulaCellTarget(new SheetName(sheetName), new CellAddress(address)),
          formula,
          FormulaCapabilityKind.EVALUABLE_NOW,
          java.util.Optional.empty(),
          java.util.Optional.empty());
    } catch (RuntimeException exception) {
      RuntimeException wrapped =
          FormulaExceptions.wrap(formulaRuntime, sheetName, address, formula, exception);
      return switch (wrapped) {
        case InvalidFormulaException invalid ->
            new CalculationReport.FormulaCapability(
                new FormulaCellTarget(
                    new SheetName(invalid.sheetName()), new CellAddress(invalid.address())),
                invalid.formula(),
                FormulaCapabilityKind.UNPARSEABLE_BY_POI,
                java.util.Optional.of(GridGrindProblemCode.INVALID_FORMULA),
                java.util.Optional.ofNullable(invalid.getMessage()));
        case MissingExternalWorkbookException missing ->
            new CalculationReport.FormulaCapability(
                new FormulaCellTarget(
                    new SheetName(missing.sheetName()), new CellAddress(missing.address())),
                missing.formula(),
                FormulaCapabilityKind.UNEVALUABLE_NOW,
                java.util.Optional.of(GridGrindProblemCode.MISSING_EXTERNAL_WORKBOOK),
                java.util.Optional.ofNullable(missing.getMessage()));
        case UnregisteredUserDefinedFunctionException unregistered ->
            new CalculationReport.FormulaCapability(
                new FormulaCellTarget(
                    new SheetName(unregistered.sheetName()),
                    new CellAddress(unregistered.address())),
                unregistered.formula(),
                FormulaCapabilityKind.UNEVALUABLE_NOW,
                java.util.Optional.of(GridGrindProblemCode.UNREGISTERED_USER_DEFINED_FUNCTION),
                java.util.Optional.ofNullable(unregistered.getMessage()));
        case UnsupportedFormulaException unsupported ->
            new CalculationReport.FormulaCapability(
                new FormulaCellTarget(
                    new SheetName(unsupported.sheetName()), new CellAddress(unsupported.address())),
                unsupported.formula(),
                FormulaCapabilityKind.UNEVALUABLE_NOW,
                java.util.Optional.of(GridGrindProblemCode.UNSUPPORTED_FORMULA),
                java.util.Optional.ofNullable(unsupported.getMessage()));
        default -> throw wrapped;
      };
    }
  }

  private static boolean isCircularReference(CellValue evaluated) {
    return evaluated != null
        && evaluated.getCellType() == CellType.ERROR
        && FormulaError.forInt(evaluated.getErrorValue()) == FormulaError.CIRCULAR_REF;
  }

  private void clearPersistedFormulaCaches() {
    for (Sheet sheet : workbook) {
      for (Row row : sheet) {
        for (Cell cell : row) {
          if (cell.getCellType() == CellType.FORMULA) {
            dev.erst.gridgrind.engine.cells.StoredFormulaCache.clear((XSSFCell) cell);
          }
        }
      }
    }
  }

  // Request-local insertion order preserves physical formula/address order; report values are
  // allocated per cell/pattern.
  @SuppressWarnings({"PMD.AvoidInstantiatingObjectsInLoops", "PMD.UseConcurrentHashMap"})
  public static SheetFormulaSurfaceReport surface(Sheet sheet) {
    Objects.requireNonNull(sheet, "sheet must not be null");
    Map<String, List<CellAddress>> formulas = new LinkedHashMap<>();
    int count = 0;
    for (Row row : sheet) {
      for (Cell cell : row) {
        if (cell.getCellType() == CellType.FORMULA) {
          formulas
              .computeIfAbsent(cell.getCellFormula(), _ -> new ArrayList<>())
              .add(
                  new CellAddress(
                      new CellReference(cell.getRowIndex(), cell.getColumnIndex())
                          .formatAsString()));
          count++;
        }
      }
    }
    List<FormulaPatternReport> patterns = new ArrayList<>(formulas.size());
    for (Map.Entry<String, List<CellAddress>> entry : formulas.entrySet()) {
      patterns.add(
          new FormulaPatternReport(entry.getKey(), entry.getValue().size(), entry.getValue()));
    }
    return new SheetFormulaSurfaceReport(
        new SheetLabel(sheet.getSheetName()), count, patterns.size(), patterns);
  }

  public static List<AnalysisFindingReport> formulaHealthFindings(
      String sheetName, org.apache.poi.ss.usermodel.Sheet sheet, FormulaRuntime formulaRuntime) {
    List<AnalysisFindingReport> findings = new ArrayList<>();
    FormulaContext formulaContext = formulaRuntime.context();
    for (Row row : sheet) {
      for (Cell cell : row) {
        if (cell.getCellType() == CellType.FORMULA) {
          analyzeFormulaCell(findings, sheetName, cell, formulaRuntime, formulaContext);
        }
      }
    }
    return List.copyOf(findings);
  }

  private static void analyzeFormulaCell(
      List<AnalysisFindingReport> findings,
      String sheetName,
      Cell cell,
      FormulaRuntime formulaRuntime,
      FormulaContext formulaContext) {
    String address = cell.getAddress().formatAsString();
    String formula = cell.getCellFormula();
    AnalysisLocationReport.Cell location =
        new AnalysisLocationReport.Cell(
            new dev.erst.gridgrind.core.vocabulary.SheetLabel(sheetName), address);
    boolean missingExternalWorkbook =
        addExternalWorkbookFindings(findings, formulaContext, formula, location);
    addUserDefinedFunctionFinding(findings, formulaContext, formula, location);
    addVolatileFunctionFindings(findings, formula, location);
    addEvaluationFindings(
        findings, formulaRuntime, formulaContext, cell, formula, location, missingExternalWorkbook);
  }

  private static boolean addExternalWorkbookFindings(
      List<AnalysisFindingReport> findings,
      FormulaContext formulaContext,
      String formula,
      AnalysisLocationReport.Cell location) {
    boolean missingExternalWorkbook = false;
    for (String workbookName : FormulaExceptions.externalWorkbookNames(formula)) {
      if (formulaContext.hasExternalWorkbookBinding(workbookName)) {
        continue;
      }
      if (formulaContext.missingWorkbookPolicy() == FormulaMissingWorkbookPolicy.USE_CACHED_VALUE) {
        findings.add(cachedExternalWorkbookFinding(formula, workbookName, location));
      } else {
        missingExternalWorkbook = true;
        findings.add(missingExternalWorkbookFinding(formula, workbookName, location));
      }
    }
    return missingExternalWorkbook;
  }

  private static AnalysisFindingReport cachedExternalWorkbookFinding(
      String formula, String workbookName, AnalysisLocationReport.Cell location) {
    return new AnalysisFindingReport(
        AnalysisFindingCode.FORMULA_USES_CACHED_EXTERNAL_VALUE,
        AnalysisSeverity.INFO,
        "External workbook uses cached result",
        "Formula references external workbook "
            + workbookName
            + " and will fall back to the cached formula result when the workbook is missing.",
        location,
        List.of(formula, workbookName));
  }

  private static AnalysisFindingReport missingExternalWorkbookFinding(
      String formula, String workbookName, AnalysisLocationReport.Cell location) {
    return new AnalysisFindingReport(
        AnalysisFindingCode.FORMULA_MISSING_EXTERNAL_WORKBOOK,
        AnalysisSeverity.ERROR,
        "External workbook is missing or unbound",
        "Formula references external workbook " + workbookName + " but no binding is configured.",
        location,
        List.of(formula, workbookName));
  }

  private static void addUserDefinedFunctionFinding(
      List<AnalysisFindingReport> findings,
      FormulaContext formulaContext,
      String formula,
      AnalysisLocationReport.Cell location) {
    String leadingFunctionName = FormulaExceptions.leadingFunctionName(formula).orElse(null);
    if (!FormulaAdapter.hasUnregisteredUserDefinedFunction(
        formulaContext, leadingFunctionName, formula)) {
      return;
    }
    findings.add(
        new AnalysisFindingReport(
            AnalysisFindingCode.FORMULA_UNREGISTERED_USER_DEFINED_FUNCTION,
            AnalysisSeverity.ERROR,
            "User-defined function is not registered",
            "Formula references user-defined function "
                + leadingFunctionName
                + " but the current formula environment does not register it.",
            location,
            List.of(formula, leadingFunctionName)));
  }

  private static void addVolatileFunctionFindings(
      List<AnalysisFindingReport> findings, String formula, AnalysisLocationReport.Cell location) {
    FormulaAdapter.volatileFunctions(formula)
        .forEach(functionName ->
            findings.add(
                new AnalysisFindingReport(
                    AnalysisFindingCode.FORMULA_VOLATILE_FUNCTION,
                    AnalysisSeverity.INFO,
                    "Volatile formula function",
                    "Formula uses volatile function " + functionName + ".",
                    location,
                    List.of(formula, functionName))));
  }

  private static void addEvaluationFindings(
      List<AnalysisFindingReport> findings,
      FormulaRuntime formulaRuntime,
      FormulaContext formulaContext,
      Cell cell,
      String formula,
      AnalysisLocationReport.Cell location,
      boolean missingExternalWorkbook) {
    try {
      var evaluated = formulaRuntime.evaluate(cell);
      if (evaluated != null && evaluated.getCellType() == CellType.ERROR) {
        findings.add(
            new AnalysisFindingReport(
                AnalysisFindingCode.FORMULA_ERROR_RESULT,
                AnalysisSeverity.ERROR,
                "Formula evaluates to an error",
                "Formula currently evaluates to "
                    + CellErrors.toReportedWireValue(FormulaError.forInt(evaluated.getErrorValue()))
                    + ".",
                location,
                List.of(formula)));
      }
    } catch (RuntimeException exception) {
      addEvaluationFailureFinding(
          findings, formulaContext, formula, location, missingExternalWorkbook, exception);
    }
  }

  private static void addEvaluationFailureFinding(
      List<AnalysisFindingReport> findings,
      FormulaContext formulaContext,
      String formula,
      AnalysisLocationReport.Cell location,
      boolean missingExternalWorkbook,
      RuntimeException exception) {
    if (FormulaExceptions.isMissingExternalWorkbookFailure(exception)) {
      if (!missingExternalWorkbook) {
        String workbookName = FormulaExceptions.missingExternalWorkbookName(exception, formula);
        findings.add(
            new AnalysisFindingReport(
                AnalysisFindingCode.FORMULA_MISSING_EXTERNAL_WORKBOOK,
                AnalysisSeverity.ERROR,
                "External workbook is missing or unbound",
                "Formula evaluation failed because external workbook "
                    + workbookName
                    + " could not be resolved.",
                location,
                List.of(formula, workbookName == null ? "" : workbookName)));
      }
      return;
    }
    if (!FormulaExceptions.isUnregisteredUserDefinedFunctionFailure(
        formulaContext, exception, formula)) {
      findings.add(
          new AnalysisFindingReport(
              AnalysisFindingCode.FORMULA_EVALUATION_FAILURE,
              AnalysisSeverity.ERROR,
              "Formula evaluation failed",
              "Formula evaluation failed: " + FormulaAdapter.exceptionMessage(exception),
              location,
              List.of(formula, exception.getClass().getSimpleName())));
    }
  }

  public static int formulaCellCount(org.apache.poi.ss.usermodel.Sheet sheet) {
    int count = 0;
    for (Row row : sheet) {
      for (Cell cell : row) {
        if (cell.getCellType() == CellType.FORMULA) {
          count++;
        }
      }
    }
    return count;
  }

  public static boolean containsExternalWorkbookReference(String formula) {
    return formula.contains("[") && formula.contains("]");
  }

  public static List<String> volatileFunctions(String formula) {
    String upper = formula.toUpperCase(Locale.ROOT);
    List<String> functions = new ArrayList<>();
    for (String candidate :
        List.of("NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT", "CELL", "INFO")) {
      if (upper.contains(candidate + "(")) {
        functions.add(candidate);
      }
    }
    return List.copyOf(functions);
  }

  public static boolean hasUnregisteredUserDefinedFunction(
      FormulaContext formulaContext, @Nullable String leadingFunctionName, String formula) {
    return leadingFunctionName != null
        && FormulaExceptions.isUnregisteredUserDefinedFunctionFailure(
            formulaContext,
            new org.apache.poi.ss.formula.eval.NotImplementedFunctionException(leadingFunctionName),
            formula);
  }

  public static String exceptionMessage(Exception exception) {
    if (exception.getMessage() == null) {
      return exception.getClass().getSimpleName();
    }
    return exception.getMessage();
  }

  /** Reads stored formula presence without evaluating or changing cached results. */
  public boolean containsFormula() {
    for (Sheet sheet : workbook) {
      for (Row row : sheet) {
        for (Cell cell : row) {
          if (cell.getCellType() == CellType.FORMULA) return true;
        }
      }
    }
    return false;
  }

  /** Checks whether the exact stored formula still owns an authored origin. */
  public boolean matchesStoredFormula(String sheetName, CellAddress address, String formula) {
    Sheet sheet = workbook.getSheet(sheetName);
    if (sheet == null) return false;
    Row row = sheet.getRow(address.rowIndex());
    Cell cell = row == null ? null : row.getCell(address.columnIndex());
    return cell != null
        && cell.getCellType() == CellType.FORMULA
        && formula.equals(cell.getCellFormula());
  }
}
