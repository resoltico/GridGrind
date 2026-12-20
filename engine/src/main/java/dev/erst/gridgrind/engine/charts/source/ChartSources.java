package dev.erst.gridgrind.engine.charts.source;

import dev.erst.gridgrind.core.model.chart.ChartDataSourceSpec;
import dev.erst.gridgrind.core.vocabulary.ProtocolDefinedNameValidation;
import dev.erst.gridgrind.core.vocabulary.TextValidation;
import dev.erst.gridgrind.engine.formulas.FormulaRuntime;
import dev.erst.gridgrind.engine.names.NamedRangeAdapter;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSource;
import org.apache.poi.xddf.usermodel.chart.XDDFDataSourcesFactory;
import org.apache.poi.xddf.usermodel.chart.XDDFNumericalDataSource;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jspecify.annotations.Nullable;

/** Resolves workbook references and scalar values for chart sources and series caches. */
public final class ChartSources {
  private ChartSources() {}

  /** Finds the matching sheet-scoped name before looking for a workbook-scoped name. */
  public static Optional<Name> resolveDefinedNameReference(XSSFSheet contextSheet, String formula) {
    if (!ProtocolDefinedNameValidation.hasIdentifierSyntax(formula)) {
      return Optional.empty();
    }

    return NamedRangeAdapter.resolveForSheet(contextSheet, formula);
  }

  /** Reads a formula cell using its persisted cached result. */
  public static CellScalar scalarFromFormula(Cell cell) {
    return scalarFromFormula(cell, null);
  }

  /** Reads the formula from a defined name, refusing names with no source. */
  public static String requiredDefinedNameFormula(Name definedName) {
    Objects.requireNonNull(definedName, "definedName must not be null");
    String refersToFormula = definedName.getRefersToFormula();
    if (refersToFormula == null || refersToFormula.isBlank()) {
      throw new IllegalArgumentException(
          "Defined name '"
              + definedName.getNameName()
              + "' does not resolve to one chart source area");
    }
    return refersToFormula;
  }

  /** Builds the category data source and caches referenced values. */
  public static XDDFDataSource<?> toCategoryDataSource(
      XSSFSheet sheet, ChartDataSourceSpec source) {
    return toCategoryDataSource(sheet, source, null);
  }

  /** Builds the category data source and caches referenced values. */
  public static XDDFDataSource<?> toCategoryDataSource(
      XSSFSheet sheet, ChartDataSourceSpec source, @Nullable FormulaRuntime formulaRuntime) {
    Objects.requireNonNull(sheet, "sheet must not be null");
    return switch (source) {
      case ChartDataSourceSpec.Reference reference -> {
        ResolvedChartSource resolved =
            resolveChartSource(sheet, reference.formula(), formulaRuntime);
        yield resolved.numeric()
            ? XDDFDataSourcesFactory.fromArray(
                resolved.numericValues().toArray(Double[]::new), resolved.referenceFormula())
            : XDDFDataSourcesFactory.fromArray(
                resolved.stringValues().toArray(String[]::new), resolved.referenceFormula());
      }
      case ChartDataSourceSpec.StringLiteral literal ->
          XDDFDataSourcesFactory.fromArray(literal.values().toArray(String[]::new));
      case ChartDataSourceSpec.NumericLiteral literal ->
          XDDFDataSourcesFactory.fromArray(literal.values().toArray(Double[]::new));
    };
  }

  /** Builds the value data source, refusing references to nonnumeric values. */
  public static XDDFNumericalDataSource<? extends Number> toValueDataSource(
      XSSFSheet sheet, ChartDataSourceSpec source) {
    return toValueDataSource(sheet, source, null);
  }

  /** Builds the value data source, refusing references to nonnumeric values. */
  public static XDDFNumericalDataSource<? extends Number> toValueDataSource(
      XSSFSheet sheet, ChartDataSourceSpec source, @Nullable FormulaRuntime formulaRuntime) {
    Objects.requireNonNull(sheet, "sheet must not be null");
    return switch (source) {
      case ChartDataSourceSpec.Reference reference -> {
        ResolvedChartSource resolved =
            resolveChartSource(sheet, reference.formula(), formulaRuntime);
        if (!resolved.numeric()) {
          throw new IllegalArgumentException(
              "Chart value source must resolve to numeric cells: " + reference.formula());
        }
        yield XDDFDataSourcesFactory.fromArray(
            resolved.numericValues().toArray(Double[]::new), resolved.referenceFormula());
      }
      case ChartDataSourceSpec.StringLiteral _ ->
          throw new IllegalArgumentException("Chart value source must be numeric");
      case ChartDataSourceSpec.NumericLiteral literal ->
          XDDFDataSourcesFactory.fromArray(literal.values().toArray(Double[]::new));
    };
  }

  /** Resolves a worksheet reference and reads its scalar values in worksheet order. */
  public static ResolvedChartSource resolveChartSource(XSSFSheet sheet, String formula) {
    return resolveChartSource(sheet, formula, null);
  }

  /** Resolves a worksheet reference and reads its scalar values in worksheet order. */
  public static ResolvedChartSource resolveChartSource(
      XSSFSheet sheet, String formula, @Nullable FormulaRuntime formulaRuntime) {
    String normalizedFormula = normalizeFormula(formula);
    ResolvedAreaReference resolved = resolveAreaReference(sheet, normalizedFormula);
    List<String> stringValues = new ArrayList<>();
    List<Double> numericValues = new ArrayList<>();
    boolean numeric = true;
    for (CellReference reference : resolved.areaReference().getAllReferencedCells()) {
      var row = resolved.sheet().getRow(reference.getRow());
      Cell cell = row == null ? null : row.getCell(reference.getCol());
      CellScalar scalar = scalar(cell, formulaRuntime);
      if (scalar.kind() == CellScalarKind.NUMERIC) {
        stringValues.add(Double.toString(scalar.number()));
        numericValues.add(scalar.number());
      } else {
        numeric = false;
        stringValues.add(Objects.requireNonNull(scalar.text(), "scalar text must not be null"));
      }
    }
    return new ResolvedChartSource(
        normalizedFormula,
        resolved.sheet(),
        resolved.areaReference(),
        numeric,
        stringValues,
        numericValues);
  }

  /** Resolves a defined name or area formula to one contiguous worksheet range. */
  public static ResolvedAreaReference resolveAreaReference(XSSFSheet contextSheet, String formula) {
    Optional<Name> definedName = resolveDefinedNameReference(contextSheet, formula);
    if (definedName.isPresent()) {
      return resolveDefinedName(contextSheet, definedName.orElseThrow());
    }

    AreaReference[] references =
        parseContiguousAreaReferences(
            NamedRangeAdapter.normalizeAreaFormulaForPoi(formula),
            "Chart source formula must resolve to one contiguous area: " + formula);
    if (references.length != 1) {
      throw new IllegalArgumentException(
          "Chart source formula must resolve to one contiguous area: " + formula);
    }
    return new ResolvedAreaReference(
        requireAreaReferenceSheet(contextSheet, references[0], formula), references[0]);
  }

  /** Resolves a title formula to an absolute, sheet-qualified cell reference. */
  public static CellReference resolveSingleCellReference(
      XSSFSheet sheet, String formula, String detailLabel) {
    ResolvedAreaReference resolved = resolveAreaReference(sheet, formula);
    if (!resolved.areaReference().isSingleCell()) {
      throw new IllegalArgumentException(
          detailLabel + " must resolve to a single cell: " + formula);
    }
    CellReference firstCell = resolved.areaReference().getFirstCell();
    return new CellReference(
        resolved.sheet().getSheetName(), firstCell.getRow(), firstCell.getCol(), true, true);
  }

  /** Renders the referenced scalar as text for a chart title. */
  public static String scalarText(XSSFSheet sheet, CellReference reference) {
    return scalarText(sheet, reference, null);
  }

  /** Renders the referenced scalar as text for a chart title. */
  public static String scalarText(
      XSSFSheet sheet, CellReference reference, @Nullable FormulaRuntime formulaRuntime) {
    XSSFSheet targetSheet =
        reference.getSheetName() == null
            ? sheet
            : requireSheet(
                sheet.getWorkbook(), reference.getSheetName(), reference.formatAsString());
    var row = targetSheet.getRow(reference.getRow());
    Cell cell = row == null ? null : row.getCell(reference.getCol());
    CellScalar scalar = scalar(cell, formulaRuntime);
    return scalar.kind() == CellScalarKind.NUMERIC
        ? Double.toString(scalar.number())
        : Objects.requireNonNull(scalar.text(), "scalar text must not be null");
  }

  /** Removes a leading equals sign from a nonblank chart formula. */
  public static String normalizeFormula(String formula) {
    String normalized = TextValidation.requireNonBlank(formula, "formula");
    return normalized.startsWith("=") ? normalized.substring(1) : normalized;
  }

  private static ResolvedAreaReference resolveDefinedName(
      XSSFSheet contextSheet, Name definedName) {
    String refersToFormula = requiredDefinedNameFormula(definedName);
    AreaReference[] references =
        parseContiguousAreaReferences(
            NamedRangeAdapter.normalizeAreaFormulaForPoi(refersToFormula),
            "Defined name '" + definedName.getNameName() + "' must resolve to one contiguous area");
    if (references.length != 1) {
      throw new IllegalArgumentException(
          "Defined name '" + definedName.getNameName() + "' must resolve to one contiguous area");
    }
    XSSFSheet resolvedSheet =
        references[0].getFirstCell().getSheetName() == null
            ? requireDefinedNameSheet(contextSheet, definedName)
            : requireSheet(
                contextSheet.getWorkbook(),
                references[0].getFirstCell().getSheetName(),
                definedName.getNameName());
    return new ResolvedAreaReference(resolvedSheet, references[0]);
  }

  private static XSSFSheet requireAreaReferenceSheet(
      XSSFSheet contextSheet, AreaReference reference, String formula) {
    String sheetName = reference.getFirstCell().getSheetName();
    return sheetName == null
        ? contextSheet
        : requireSheet(contextSheet.getWorkbook(), sheetName, formula);
  }

  private static XSSFSheet requireDefinedNameSheet(XSSFSheet contextSheet, Name definedName) {
    if (definedName.getSheetIndex() >= 0) {
      return contextSheet.getWorkbook().getSheetAt(definedName.getSheetIndex());
    }
    return contextSheet;
  }

  private static AreaReference[] parseContiguousAreaReferences(
      String formula, String failureMessage) {
    try {
      return AreaReference.generateContiguous(SpreadsheetVersion.EXCEL2007, formula);
    } catch (IllegalArgumentException | IllegalStateException exception) {
      throw new IllegalArgumentException(failureMessage, exception);
    }
  }

  private static XSSFSheet requireSheet(XSSFWorkbook workbook, String sheetName, String formula) {
    XSSFSheet sheet = workbook.getSheet(sheetName);
    if (sheet == null) {
      throw new IllegalArgumentException(
          "Chart source formula '" + formula + "' resolves to missing sheet '" + sheetName + "'");
    }
    return sheet;
  }

  private static CellScalar scalar(@Nullable Cell cell, @Nullable FormulaRuntime formulaRuntime) {
    if (cell == null) {
      return new CellScalar(CellScalarKind.STRING, "", 0d);
    }
    return switch (cell.getCellType()) {
      case STRING -> new CellScalar(CellScalarKind.STRING, cell.getStringCellValue(), 0d);
      case NUMERIC -> new CellScalar(CellScalarKind.NUMERIC, null, cell.getNumericCellValue());
      case BOOLEAN ->
          new CellScalar(CellScalarKind.STRING, Boolean.toString(cell.getBooleanCellValue()), 0d);
      case BLANK, _NONE -> new CellScalar(CellScalarKind.STRING, "", 0d);
      case FORMULA -> scalarFromFormula(cell, formulaRuntime);
      case ERROR ->
          throw new IllegalArgumentException("Chart source cells must not contain error values");
    };
  }

  /** Reads the cached scalar or evaluates the formula with the caller’s formula runtime. */
  public static CellScalar scalarFromFormula(Cell cell, @Nullable FormulaRuntime formulaRuntime) {
    Objects.requireNonNull(cell, "cell must not be null");
    if (formulaRuntime != null) {
      var value = formulaRuntime.evaluate(cell);
      if (value == null) return new CellScalar(CellScalarKind.STRING, "", 0d);
      return switch (value.getCellType()) {
        case STRING -> new CellScalar(CellScalarKind.STRING, value.getStringValue(), 0d);
        case NUMERIC -> new CellScalar(CellScalarKind.NUMERIC, null, value.getNumberValue());
        case BOOLEAN ->
            new CellScalar(CellScalarKind.STRING, Boolean.toString(value.getBooleanValue()), 0d);
        case BLANK, _NONE -> new CellScalar(CellScalarKind.STRING, "", 0d);
        case ERROR ->
            throw new IllegalArgumentException(
                "Chart source formulas must not contain error values");
        case FORMULA ->
            throw new IllegalArgumentException("Chart source formula has no usable scalar");
      };
    }
    if (!(cell instanceof org.apache.poi.xssf.usermodel.XSSFCell stored)) {
      throw new IllegalArgumentException("A chart cache requires an OOXML formula cell.");
    }
    var value =
        dev.erst.gridgrind.engine.cells.StoredFormulaCache.read(stored)
            .orElseThrow(() ->
                new IllegalArgumentException(
                    "A final chart formula source requires a usable stored formula result."));
    return switch (value) {
      case dev.erst.gridgrind.core.model.value.CellValue.Text text ->
          new CellScalar(CellScalarKind.STRING, text.value(), 0d);
      case dev.erst.gridgrind.core.model.value.CellValue.NumberValue number ->
          new CellScalar(CellScalarKind.NUMERIC, null, number.value());
      case dev.erst.gridgrind.core.model.value.CellValue.BooleanValue flag ->
          new CellScalar(CellScalarKind.STRING, Boolean.toString(flag.value()), 0d);
      case dev.erst.gridgrind.core.model.value.CellValue.ErrorValue _ ->
          throw new IllegalArgumentException("Chart source formulas must not cache error values");
      case dev.erst.gridgrind.core.model.value.CellValue.Blank _ ->
          throw new IllegalStateException("A stored formula cache must contain a scalar.");
    };
  }

  /** A contiguous source range paired with its resolved worksheet. */
  public record ResolvedAreaReference(XSSFSheet sheet, AreaReference areaReference) {
    public ResolvedAreaReference {
      Objects.requireNonNull(sheet, "sheet must not be null");
      Objects.requireNonNull(areaReference, "areaReference must not be null");
    }
  }

  /** Resolved source coordinates and the values carried by the series cache. */
  public record ResolvedChartSource(
      String referenceFormula,
      XSSFSheet sheet,
      AreaReference areaReference,
      boolean numeric,
      List<String> stringValues,
      List<Double> numericValues) {
    public ResolvedChartSource {
      Objects.requireNonNull(referenceFormula, "referenceFormula must not be null");
      Objects.requireNonNull(sheet, "sheet must not be null");
      Objects.requireNonNull(areaReference, "areaReference must not be null");
      stringValues =
          List.copyOf(Objects.requireNonNull(stringValues, "stringValues must not be null"));
      numericValues =
          List.copyOf(Objects.requireNonNull(numericValues, "numericValues must not be null"));
    }
  }

  /** The scalar representations accepted by chart caches. */
  public enum CellScalarKind {
    STRING,
    NUMERIC
  }

  /** A chart scalar with a value selected by its kind. */
  public record CellScalar(CellScalarKind kind, @Nullable String text, double number) {
    public CellScalar {
      Objects.requireNonNull(kind, "kind must not be null");
      if (kind == CellScalarKind.STRING) {
        Objects.requireNonNull(text, "text must not be null");
      }
    }
  }
}
