package dev.erst.gridgrind.engine.formulas;

import dev.erst.gridgrind.core.model.formula.FormulaMissingWorkbookPolicy;
import dev.erst.gridgrind.core.model.formula.FormulaUdfFunctionSpec;
import dev.erst.gridgrind.core.model.formula.FormulaUdfToolpackSpec;
import dev.erst.gridgrind.core.model.formula.ResolvedExternalWorkbook;
import dev.erst.gridgrind.core.model.formula.ResolvedFormulaEnvironment;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbooks;
import dev.erst.gridgrind.engine.poi.FormulaWrites;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.concurrent.ConcurrentHashMap;
import java.util.function.Supplier;
import java.util.regex.Pattern;
import org.apache.poi.ss.formula.OperationEvaluationContext;
import org.apache.poi.ss.formula.eval.AreaEval;
import org.apache.poi.ss.formula.eval.BlankEval;
import org.apache.poi.ss.formula.eval.BoolEval;
import org.apache.poi.ss.formula.eval.ErrorEval;
import org.apache.poi.ss.formula.eval.MissingArgEval;
import org.apache.poi.ss.formula.eval.NumberEval;
import org.apache.poi.ss.formula.eval.RefEval;
import org.apache.poi.ss.formula.eval.StringEval;
import org.apache.poi.ss.formula.eval.ValueEval;
import org.apache.poi.ss.formula.functions.FreeRefFunction;
import org.apache.poi.ss.formula.udf.DefaultUDFFinder;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CellValue;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/** Abstracts formula evaluation, caching, and environment setup behind a GridGrind-owned seam. */
@SuppressWarnings(
    "PMD.ExcessiveImports") // Evaluator boundary spans canonical UDF and external-workbook
// contracts.
public interface FormulaRuntime extends AutoCloseable {
  Pattern ARGUMENT_PLACEHOLDER_PATTERN =
      Pattern.compile("\\bARG([1-9][0-9]*)\\b", Pattern.CASE_INSENSITIVE);
  String SCRATCH_ARGUMENT_NAME_PREFIX = "_GRIDGRIND_ARG_";

  /** Evaluates one formula cell and returns the computed value, or null when POI reports none. */
  CellValue evaluate(Cell cell);

  /** Evaluates one formula cell and stores its cached result while leaving the cell as FORMULA. */
  CellType evaluateFormulaCell(Cell cell);

  /** Reuses dependency results while the caller owns mutation invalidation. */
  default <T> T reuseCachedResults(Supplier<T> operation) {
    return operation.get();
  }

  /** Clears all cached evaluator results owned by this workbook runtime. */
  void clearCachedResults();

  /** Formats one cell through the supplied POI formatter and this runtime's evaluator. */
  String displayValue(DataFormatter formatter, Cell cell);

  /** Returns the evaluator configuration used for analysis and diagnostics. */
  FormulaContext context();

  @Override
  default void close() throws IOException {
    // The default runtime owns no additional closeable resources.
  }

  /** Creates the default runtime backed only by the supplied Apache POI evaluator. */
  public static FormulaRuntime poi(FormulaEvaluator formulaEvaluator) {
    return new PoiExcelFormulaRuntime(
        formulaEvaluator, FormulaContext.from(ResolvedFormulaEnvironment.defaults()), List.of());
  }

  /** Creates the production runtime backed by Apache POI plus GridGrind formula environment. */
  @SuppressWarnings("PMD.CloseResource")
  public static FormulaRuntime poi(XSSFWorkbook workbook, ResolvedFormulaEnvironment environment)
      throws IOException {
    Objects.requireNonNull(workbook, "workbook must not be null");
    ResolvedFormulaEnvironment configuredEnvironment =
        environment == null ? ResolvedFormulaEnvironment.defaults() : environment;
    validateUdfTemplates(configuredEnvironment.udfToolpacks());
    registerUdfToolpacks(workbook, configuredEnvironment.udfToolpacks());

    List<ReferencedWorkbookHandle> referencedWorkbooks = new ArrayList<>();
    Map<String, FormulaEvaluator> referencedEvaluators = new ConcurrentHashMap<>();
    if (!configuredEnvironment.externalWorkbooks().isEmpty()) {
      try {
        for (ResolvedExternalWorkbook binding : configuredEnvironment.externalWorkbooks()) {
          ReferencedWorkbookHandle referencedWorkbook =
              openReferencedWorkbook(binding, configuredEnvironment);
          referencedWorkbooks.add(referencedWorkbook);
          workbook.linkExternalWorkbook(binding.workbookName(), referencedWorkbook.workbook());
        }
      } catch (IOException | RuntimeException exception) {
        closeReferencedWorkbooks(referencedWorkbooks);
        throw exception;
      }
    }

    FormulaEvaluator formulaEvaluator = workbook.getCreationHelper().createFormulaEvaluator();
    formulaEvaluator.setIgnoreMissingWorkbooks(
        configuredEnvironment.missingWorkbookPolicy()
            == FormulaMissingWorkbookPolicy.USE_CACHED_VALUE);

    if (!referencedWorkbooks.isEmpty()) {
      for (ReferencedWorkbookHandle referencedWorkbook : referencedWorkbooks) {
        referencedEvaluators.put(
            referencedWorkbook.workbookName(), referencedWorkbook.formulaEvaluator());
      }
      formulaEvaluator.setupReferencedWorkbooks(referencedEvaluators);
    }

    return new PoiExcelFormulaRuntime(
        formulaEvaluator,
        FormulaContext.from(configuredEnvironment),
        referencedWorkbooks.stream().map(ReferencedWorkbookHandle::workbook).toList());
  }

  /** Validates every authored UDF template against a scratch workbook before runtime setup. */
  public static void validateUdfTemplates(List<FormulaUdfToolpackSpec> udfToolpacks) {
    for (FormulaUdfToolpackSpec toolpack : udfToolpacks) {
      for (FormulaUdfFunctionSpec function : toolpack.functions()) {
        validateUdfTemplate(function);
      }
    }
  }

  /** Returns the reserved scratch defined-name used to bind one template argument. */
  public static String scratchArgumentName(int oneBasedIndex) {
    return SCRATCH_ARGUMENT_NAME_PREFIX + oneBasedIndex;
  }

  /** Rewrites authored `ARGn` placeholders into workbook-scoped scratch defined names. */
  public static String toScratchFormula(String formulaTemplate) {
    java.util.regex.Matcher matcher = ARGUMENT_PLACEHOLDER_PATTERN.matcher(formulaTemplate);
    StringBuilder translated = new StringBuilder();
    while (matcher.find()) {
      matcher.appendReplacement(
          translated, scratchArgumentName(Integer.parseInt(matcher.group(1))));
    }
    matcher.appendTail(translated);
    return translated.toString();
  }

  /** Parses one UDF template inside a scratch workbook to reject invalid formulas early. */
  public static void validateUdfTemplate(FormulaUdfFunctionSpec function) {
    try (XSSFWorkbook scratchWorkbook = new XSSFWorkbook()) {
      org.apache.poi.xssf.usermodel.XSSFSheet argsSheet = scratchWorkbook.createSheet("Args");
      org.apache.poi.xssf.usermodel.XSSFSheet calcSheet = scratchWorkbook.createSheet("Calc");
      int placeholderCount = function.maximumArgumentCount();
      for (int index = 0; index < placeholderCount; index++) {
        defineScratchArgument(scratchWorkbook, argsSheet, index);
      }
      Cell formulaCell = calcSheet.createRow(0).createCell(0);
      FormulaWrites.setScratchFormula(
          formulaCell,
          toScratchFormula(function.formulaTemplate()),
          "user-defined function " + function.name());
    } catch (IOException | RuntimeException exception) {
      throw new IllegalArgumentException(
          "Invalid formulaTemplate for user-defined function "
              + function.name()
              + ": "
              + function.formulaTemplate(),
          exception);
    }
  }

  /** Creates or refreshes one scratch-cell/name binding used while validating UDF templates. */
  public static void defineScratchArgument(
      XSSFWorkbook scratchWorkbook,
      org.apache.poi.xssf.usermodel.XSSFSheet argsSheet,
      int zeroBasedIndex) {
    org.apache.poi.ss.usermodel.Row row = argsSheet.getRow(zeroBasedIndex);
    if (row == null) {
      row = argsSheet.createRow(zeroBasedIndex);
    }
    row.createCell(0).setCellValue(zeroBasedIndex + 1.0d);
    org.apache.poi.ss.usermodel.Name name = scratchWorkbook.createName();
    name.setNameName(scratchArgumentName(zeroBasedIndex + 1));
    name.setRefersToFormula("Args!$A$" + (zeroBasedIndex + 1));
  }

  /** Registers authored UDF toolpacks with the target workbook's evaluator environment. */
  public static void registerUdfToolpacks(
      Workbook workbook, List<FormulaUdfToolpackSpec> udfToolpacks) {
    Objects.requireNonNull(workbook, "workbook must not be null");
    if (udfToolpacks.isEmpty()) {
      return;
    }
    List<String> names = new ArrayList<>();
    List<FreeRefFunction> functions = new ArrayList<>();
    for (FormulaUdfToolpackSpec toolpack : udfToolpacks) {
      for (FormulaUdfFunctionSpec function : toolpack.functions()) {
        names.add(function.name());
        functions.add(new TemplateFormulaUdfFunction(function));
      }
    }
    workbook.addToolPack(
        new DefaultUDFFinder(
            names.toArray(String[]::new), functions.toArray(FreeRefFunction[]::new)));
  }

  /** Opens and configures one externally linked workbook required for formula evaluation. */
  public static ReferencedWorkbookHandle openReferencedWorkbook(
      ResolvedExternalWorkbook binding, ResolvedFormulaEnvironment environment) throws IOException {
    Workbook referencedWorkbook = XssfWorkbooks.openReferencedSource(binding);
    try {
      registerUdfToolpacks(referencedWorkbook, environment.udfToolpacks());
      FormulaEvaluator referencedEvaluator =
          referencedWorkbook.getCreationHelper().createFormulaEvaluator();
      referencedEvaluator.setIgnoreMissingWorkbooks(
          environment.missingWorkbookPolicy() == FormulaMissingWorkbookPolicy.USE_CACHED_VALUE);
      return new ReferencedWorkbookHandle(
          binding.workbookName(), referencedWorkbook, referencedEvaluator);
    } catch (RuntimeException failure) {
      closeReferencedAfterFailure(referencedWorkbook, failure);
      throw failure;
    }
  }

  private static void closeReferencedAfterFailure(Workbook workbook, RuntimeException failure) {
    try {
      workbook.close();
    } catch (IOException closeFailure) {
      failure.addSuppressed(closeFailure);
    }
  }

  /** Closes all linked-workbook handles, aggregating any IO failures into one exception. */
  @SuppressWarnings("PMD.CloseResource")
  public static void closeReferencedWorkbooks(List<ReferencedWorkbookHandle> referencedWorkbooks)
      throws IOException {
    IOException failure = null;
    for (ReferencedWorkbookHandle referencedWorkbook : referencedWorkbooks) {
      try {
        referencedWorkbook.close();
      } catch (IOException exception) {
        if (failure == null) {
          failure = exception;
        } else {
          failure.addSuppressed(exception);
        }
      }
    }
    if (failure != null) {
      throw failure;
    }
  }

  /** Closes raw referenced workbooks, preserving every close failure as suppressed data. */
  @SuppressWarnings("PMD.CloseResource")
  public static void closeAll(List<Workbook> referencedWorkbooks) throws IOException {
    IOException failure = null;
    for (Workbook referencedWorkbook : referencedWorkbooks) {
      try {
        referencedWorkbook.close();
      } catch (IOException exception) {
        if (failure == null) {
          failure = exception;
        } else {
          failure.addSuppressed(exception);
        }
      }
    }
    if (failure != null) {
      throw failure;
    }
  }

  /** Owns one externally linked workbook plus the evaluator configured for that link. */
  record ReferencedWorkbookHandle(
      String workbookName, Workbook workbook, FormulaEvaluator formulaEvaluator)
      implements AutoCloseable {
    public ReferencedWorkbookHandle {
      Objects.requireNonNull(workbookName, "workbookName must not be null");
      Objects.requireNonNull(workbook, "workbook must not be null");
      Objects.requireNonNull(formulaEvaluator, "formulaEvaluator must not be null");
    }

    @Override
    public void close() throws IOException {
      workbook.close();
    }
  }

  /** Production runtime that delegates evaluation and display formatting to Apache POI. */
  final class PoiExcelFormulaRuntime implements FormulaRuntime {
    private final FormulaEvaluator formulaEvaluator;
    private final FormulaContext context;
    private final List<Workbook> referencedWorkbooks;
    private boolean reuseCachedResults;

    PoiExcelFormulaRuntime(
        FormulaEvaluator formulaEvaluator,
        FormulaContext context,
        List<Workbook> referencedWorkbooks) {
      this.formulaEvaluator =
          Objects.requireNonNull(formulaEvaluator, "formulaEvaluator must not be null");
      this.context = Objects.requireNonNull(context, "context must not be null");
      this.referencedWorkbooks = List.copyOf(referencedWorkbooks);
    }

    @Override
    public FormulaContext context() {
      return context;
    }

    @Override
    public <T> T reuseCachedResults(Supplier<T> operation) {
      boolean previous = reuseCachedResults;
      reuseCachedResults = true;
      try {
        return operation.get();
      } finally {
        reuseCachedResults = previous;
      }
    }

    @Override
    public CellValue evaluate(Cell cell) {
      Objects.requireNonNull(cell, "cell must not be null");
      if (!reuseCachedResults) {
        clearCachedResults();
      }
      try {
        return formulaEvaluator.evaluate(cell);
      } catch (StackOverflowError failure) {
        throw new FormulaEvaluationLimitException(failure);
      }
    }

    @Override
    public CellType evaluateFormulaCell(Cell cell) {
      Objects.requireNonNull(cell, "cell must not be null");
      try {
        return formulaEvaluator.evaluateFormulaCell(cell);
      } catch (StackOverflowError failure) {
        throw new FormulaEvaluationLimitException(failure);
      }
    }

    @Override
    public void clearCachedResults() {
      formulaEvaluator.clearAllCachedResultValues();
    }

    @Override
    public String displayValue(DataFormatter formatter, Cell cell) {
      Objects.requireNonNull(formatter, "formatter must not be null");
      Objects.requireNonNull(cell, "cell must not be null");
      if (!reuseCachedResults) {
        clearCachedResults();
      }
      try {
        return formatter.formatCellValue(cell, formulaEvaluator);
      } catch (StackOverflowError failure) {
        throw new FormulaEvaluationLimitException(failure);
      }
    }

    @Override
    public void close() throws IOException {
      closeAll(referencedWorkbooks);
    }
  }

  /** Template-backed UDF adapter using a per-evaluation scratch workbook. */
  final class TemplateFormulaUdfFunction implements FreeRefFunction {
    private final FormulaUdfFunctionSpec function;

    TemplateFormulaUdfFunction(FormulaUdfFunctionSpec function) {
      this.function = Objects.requireNonNull(function, "function must not be null");
    }

    @Override
    public ValueEval evaluate(ValueEval[] args, OperationEvaluationContext ec) {
      if (args.length < function.minimumArgumentCount()
          || args.length > function.maximumArgumentCount()) {
        return ErrorEval.VALUE_INVALID;
      }
      try (XSSFWorkbook scratchWorkbook = new XSSFWorkbook()) {
        org.apache.poi.xssf.usermodel.XSSFSheet argsSheet = scratchWorkbook.createSheet("Args");
        org.apache.poi.xssf.usermodel.XSSFSheet calcSheet = scratchWorkbook.createSheet("Calc");
        int nextStartRow = 0;
        for (int index = 0; index < args.length; index++) {
          org.apache.poi.ss.util.CellRangeAddress address =
              writeArgument(argsSheet, nextStartRow, args[index]);
          org.apache.poi.ss.usermodel.Name name = scratchWorkbook.createName();
          name.setNameName(scratchArgumentName(index + 1));
          name.setRefersToFormula("Args!" + absoluteAreaReference(address));
          nextStartRow = address.getLastRow() + 2;
        }
        Cell formulaCell = calcSheet.createRow(0).createCell(0);
        FormulaWrites.setScratchFormula(
            formulaCell,
            toScratchFormula(function.formulaTemplate()),
            "user-defined function " + function.name());
        return toValueEval(
            scratchWorkbook.getCreationHelper().createFormulaEvaluator().evaluate(formulaCell));
      } catch (RuntimeException | IOException exception) {
        return ErrorEval.VALUE_INVALID;
      }
    }

    static org.apache.poi.ss.util.CellRangeAddress writeArgument(
        org.apache.poi.xssf.usermodel.XSSFSheet argsSheet, int startRow, ValueEval argument) {
      if (argument instanceof RefEval refEval) {
        if (refEval.getNumberOfSheets() != 1) {
          throw new IllegalArgumentException(
              "3D references are not supported in template-backed UDF arguments");
        }
        writeScalarValue(
            cell(argsSheet, startRow, 0), refEval.getInnerValueEval(refEval.getFirstSheetIndex()));
        return new org.apache.poi.ss.util.CellRangeAddress(startRow, startRow, 0, 0);
      }
      if (argument instanceof AreaEval areaEval) {
        for (int rowOffset = 0; rowOffset < areaEval.getHeight(); rowOffset++) {
          for (int columnOffset = 0; columnOffset < areaEval.getWidth(); columnOffset++) {
            writeScalarValue(
                cell(argsSheet, startRow + rowOffset, columnOffset),
                areaEval.getRelativeValue(rowOffset, columnOffset));
          }
        }
        return new org.apache.poi.ss.util.CellRangeAddress(
            startRow, startRow + areaEval.getHeight() - 1, 0, areaEval.getWidth() - 1);
      }
      writeScalarValue(cell(argsSheet, startRow, 0), argument);
      return new org.apache.poi.ss.util.CellRangeAddress(startRow, startRow, 0, 0);
    }

    static Cell cell(org.apache.poi.xssf.usermodel.XSSFSheet sheet, int rowIndex, int columnIndex) {
      org.apache.poi.ss.usermodel.Row row = sheet.getRow(rowIndex);
      if (row == null) {
        row = sheet.createRow(rowIndex);
      }
      Cell cell = row.getCell(columnIndex);
      return cell == null ? row.createCell(columnIndex) : cell;
    }

    static void writeScalarValue(Cell cell, ValueEval valueEval) {
      switch (valueEval) {
        case BlankEval _ -> cell.setBlank();
        case MissingArgEval _ -> cell.setBlank();
        case NumberEval numberEval -> cell.setCellValue(numberEval.getNumberValue());
        case StringEval stringEval -> cell.setCellValue(stringEval.getStringValue());
        case BoolEval boolEval -> cell.setCellValue(boolEval.getBooleanValue());
        case ErrorEval errorEval -> cell.setCellErrorValue((byte) errorEval.getErrorCode());
        case RefEval _ ->
            throw new IllegalArgumentException("Nested RefEval values are not supported");
        case AreaEval _ ->
            throw new IllegalArgumentException("Nested AreaEval values are not supported");
        case null, default ->
            throw new IllegalArgumentException("Unsupported ValueEval: " + valueEval);
      }
    }

    static String absoluteAreaReference(org.apache.poi.ss.util.CellRangeAddress address) {
      return absoluteCellReference(address.getFirstRow(), address.getFirstColumn())
          + ":"
          + absoluteCellReference(address.getLastRow(), address.getLastColumn());
    }

    static String absoluteCellReference(int rowIndex, int columnIndex) {
      return new org.apache.poi.ss.util.CellReference(rowIndex, columnIndex).formatAsString(true);
    }

    static ValueEval toValueEval(CellValue value) {
      if (value == null) {
        return BlankEval.instance;
      }
      return toValueEval(
          value.getCellType(),
          value.getNumberValue(),
          value.getBooleanValue(),
          value.getStringValue(),
          value.getErrorValue());
    }

    static ValueEval toValueEval(
        CellType cellType,
        double numberValue,
        boolean booleanValue,
        String stringValue,
        int errorValue) {
      return switch (cellType) {
        case NUMERIC -> new NumberEval(numberValue);
        case STRING -> new StringEval(stringValue);
        case BOOLEAN -> BoolEval.valueOf(booleanValue);
        case ERROR -> ErrorEval.valueOf(errorValue);
        case BLANK, _NONE -> BlankEval.instance;
        case FORMULA -> throw new IllegalStateException("Scratch evaluator returned FORMULA");
      };
    }
  }
}
