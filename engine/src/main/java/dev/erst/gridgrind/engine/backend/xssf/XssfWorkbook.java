package dev.erst.gridgrind.engine.backend.xssf;

import dev.erst.gridgrind.core.model.formula.ResolvedFormulaEnvironment;
import dev.erst.gridgrind.core.model.security.OoxmlPackageSecurityReport;
import dev.erst.gridgrind.core.model.value.ExcelDateSystem;
import dev.erst.gridgrind.core.result.SheetSummaryReport;
import dev.erst.gridgrind.core.result.WorkbookSummary;
import dev.erst.gridgrind.engine.customxml.CustomXmlAdapter;
import dev.erst.gridgrind.engine.formulas.FormulaAdapter;
import dev.erst.gridgrind.engine.formulas.FormulaContext;
import dev.erst.gridgrind.engine.formulas.FormulaRuntime;
import dev.erst.gridgrind.engine.names.NamedRangeAdapter;
import dev.erst.gridgrind.engine.protection.ProtectionAdapter;
import java.io.IOException;
import java.nio.file.Path;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.function.Supplier;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * High-level workbook wrapper around Apache POI for creation, loading, saving, and sheet access.
 */
public final class XssfWorkbook implements AutoCloseable {
  private final WorkbookContext context;
  private final FormulaAdapter formulas;
  private final SheetCollectionAdapter sheets;
  private final CustomXmlAdapter customXml;
  private final ProtectionAdapter protection;
  private final NamedRangeAdapter names;
  private final WorkbookPersistence persistence;
  private boolean mutatedSinceOpen;

  @SuppressWarnings(
      "PMD.UseConcurrentHashMap") // A workbook owns its authored chart order on one execution
  // thread.
  private final java.util.Map<AuthoredChart, org.apache.poi.xssf.usermodel.XSSFChart>
      authoredCharts = new java.util.LinkedHashMap<>();

  private record AuthoredChart(org.apache.poi.xssf.usermodel.XSSFSheet sheet, String name) {}

  XssfWorkbook(XSSFWorkbook workbook) {
    this(
        workbook,
        FormulaRuntime.poi(workbook.getCreationHelper().createFormulaEvaluator()),
        Optional.empty(),
        OoxmlPackageSecurityReport.none(),
        Optional.empty());
  }

  XssfWorkbook(XSSFWorkbook workbook, ResolvedFormulaEnvironment formulaEnvironment)
      throws IOException {
    this(
        workbook,
        FormulaRuntime.poi(workbook, formulaEnvironment),
        Optional.empty(),
        OoxmlPackageSecurityReport.none(),
        Optional.empty());
  }

  XssfWorkbook(XSSFWorkbook workbook, FormulaRuntime formulaRuntime) {
    this(
        workbook,
        formulaRuntime,
        Optional.empty(),
        OoxmlPackageSecurityReport.none(),
        Optional.empty());
  }

  XssfWorkbook(
      XSSFWorkbook workbook,
      FormulaRuntime formulaRuntime,
      Optional<Path> sourcePath,
      OoxmlPackageSecurityReport loadedPackageSecurity,
      Optional<String> sourceEncryptionPassword) {
    workbook.setEscapeLiteralUnicodeSequences(true);
    this.context =
        new WorkbookContext(
            workbook, formulaRuntime, sourcePath, loadedPackageSecurity, sourceEncryptionPassword);
    this.formulas =
        new FormulaAdapter(
            workbook, formulaRuntime, this::markPackageMutated, context.arrayFormulas());
    this.sheets = new SheetCollectionAdapter(this);
    this.customXml = new CustomXmlAdapter(xssfWorkbook());
    this.protection = new ProtectionAdapter(xssfWorkbook());
    this.names = new NamedRangeAdapter(this);
    this.persistence = new WorkbookPersistence(this);
  }

  /** Adapts a POI evaluator into the GridGrind-owned formula runtime seam. */
  XssfWorkbook(XSSFWorkbook workbook, FormulaEvaluator formulaEvaluator) {
    this(workbook, FormulaRuntime.poi(formulaEvaluator));
  }

  void recordAuthoredChart(String sheetName, String name) {
    var sheet = SheetCollectionAdapter.requiredSheet(xssfWorkbook(), sheetName);
    authoredCharts.put(new AuthoredChart(sheet, name), requiredChart(sheet, name));
  }

  /** Carries live authored chart ownership to the corresponding frames on a copied worksheet. */
  @SuppressWarnings(
      "PMD.AvoidInstantiatingObjectsInLoops") // Each clone needs its own sheet/name identity.
  void recordCopiedAuthoredCharts(
      org.apache.poi.xssf.usermodel.XSSFSheet source,
      org.apache.poi.xssf.usermodel.XSSFSheet copy) {
    var originals =
        authoredCharts.entrySet().stream()
            .filter(entry -> entry.getKey().sheet().equals(source))
            .filter(entry ->
                findChart(source, entry.getKey().name())
                    .filter(entry.getValue()::equals)
                    .isPresent())
            .toList();
    for (var entry : originals) {
      String name = entry.getKey().name();
      var clone = requiredChart(copy, name);
      if (clone
          .getPackagePart()
          .getPartName()
          .equals(entry.getValue().getPackagePart().getPartName())) {
        throw new IllegalArgumentException(
            "COPY_SHEET cannot establish separate ownership of chart " + name + ".");
      }
      authoredCharts.put(new AuthoredChart(copy, name), clone);
    }
  }

  /** Materializes chart caches from final cell scalars. */
  public void finalizeAuthoredCharts(Optional<String> workbookFilename) {
    authoredCharts
        .entrySet()
        .removeIf(entry ->
            xssfWorkbook().getSheetIndex(entry.getKey().sheet()) < 0
                || findChart(entry.getKey().sheet(), entry.getKey().name())
                    .filter(entry.getValue()::equals)
                    .isEmpty());
    authoredCharts.forEach((key, chart) ->
        dev.erst.gridgrind.engine.charts.ChartCaches.process(
            key.sheet(), chart, workbookFilename, false));
  }

  /** Rechecks each authored chart against staged worksheet cells. */
  public void verifyAuthoredCharts(XssfWorkbook staged, Optional<String> workbookFilename) {
    authoredCharts
        .keySet()
        .forEach(key -> {
          var reopenedSheet =
              SheetCollectionAdapter.requiredSheet(
                  staged.xssfWorkbook(), key.sheet().getSheetName());
          var reopenedChart = requiredChart(reopenedSheet, key.name());
          dev.erst.gridgrind.engine.charts.ChartCaches.process(
              reopenedSheet, reopenedChart, workbookFilename, true);
        });
  }

  /** Rebinds known workbook-local names in imported charts before saving under a new filename. */
  public java.util.List<ReboundChart> rebindImportedChartNames(
      String sourceFilename, String destinationFilename) {
    var authored = java.util.Set.copyOf(authoredCharts.values());
    var rebound = new java.util.ArrayList<ReboundChart>();
    for (var rawSheet : xssfWorkbook()) {
      var sheet = (org.apache.poi.xssf.usermodel.XSSFSheet) rawSheet;
      var drawing = sheet.getDrawingPatriarch();
      if (drawing == null) continue;
      for (var chart : drawing.getCharts()) {
        if (authored.contains(chart)) continue;
        dev.erst.gridgrind.engine.charts.ChartCaches.rebindSelfReferences(
                sheet, chart, sourceFilename, destinationFilename)
            .ifPresent(expected ->
                rebound.add(
                    new ReboundChart(
                        sheet.getSheetName(),
                        Objects.requireNonNull(drawing.getRelationId(chart)),
                        expected)));
      }
    }
    return java.util.List.copyOf(rebound);
  }

  /**
   * Identifies a rebound imported chart and verifies its references and caches in the staged view.
   */
  public record ReboundChart(
      String sheetName,
      String relationId,
      dev.erst.gridgrind.engine.charts.ChartCaches.PreservedChart expected) {
    /** Refuses publication if the saved chart's referenced or cached data changed unexpectedly. */
    public void verify(XssfWorkbook staged) {
      var sheet = SheetCollectionAdapter.requiredSheet(staged.xssfWorkbook(), sheetName);
      var drawing = sheet.getDrawingPatriarch();
      if (drawing != null
          && drawing.getRelationById(relationId)
              instanceof org.apache.poi.xssf.usermodel.XSSFChart chart
          && expected.equals(
              dev.erst.gridgrind.engine.charts.ChartCaches.preservationSnapshot(chart))) {
        return;
      }
      throw new IllegalArgumentException(
          "Staged imported chart references or caches differ on sheet "
              + sheetName
              + " for drawing relationship "
              + relationId
              + ".");
    }
  }

  private static org.apache.poi.xssf.usermodel.XSSFChart requiredChart(
      org.apache.poi.xssf.usermodel.XSSFSheet sheet, String name) {
    return findChart(sheet, name)
        .orElseThrow(() -> new IllegalArgumentException("Missing authored chart " + name));
  }

  private static Optional<org.apache.poi.xssf.usermodel.XSSFChart> findChart(
      org.apache.poi.xssf.usermodel.XSSFSheet sheet, String name) {
    var drawing = sheet.getDrawingPatriarch();
    if (drawing == null) return Optional.empty();
    for (var shape : drawing.getShapes()) {
      if (shape instanceof org.apache.poi.xssf.usermodel.XSSFGraphicFrame frame
          && name.equals(frame.getShapeName())) {
        return Optional.ofNullable(
            dev.erst.gridgrind.engine.charts.ChartAdapter.chartForGraphicFrame(drawing, frame));
      }
    }
    return Optional.empty();
  }

  /** Returns the formula-operation surface for evaluation, cache management, and diagnostics. */
  public FormulaAdapter formulas() {
    return formulas;
  }

  /** Refuses incomplete declared arrays before a staged workbook can be accepted. */
  public void requireCompleteArrays() {
    context.arrayFormulas().requireComplete(xssfWorkbook());
  }

  /** Returns the grouped sheet lifecycle, visibility, and protection surface. */
  public SheetCollectionAdapter sheets() {
    return sheets;
  }

  /** Returns the workbook custom-XML mapping surface. */
  public CustomXmlAdapter customXml() {
    return customXml;
  }

  /** Returns the workbook-level protection surface. */
  public ProtectionAdapter protection() {
    return protection;
  }

  /** Returns the workbook defined-name authoring and inspection surface. */
  public NamedRangeAdapter names() {
    return names;
  }

  /** Returns the workbook persistence and source-metadata surface. */
  public WorkbookPersistence persistence() {
    return persistence;
  }

  /** Returns the named sheet, creating it if necessary. */
  public XssfSheet getOrCreateSheet(String sheetName) {
    return sheets().getOrCreateSheet(sheetName);
  }

  /** Returns an existing sheet. */
  public XssfSheet sheet(String sheetName) {
    return sheets().sheet(sheetName);
  }

  /** Reuses evaluation results for an execution whose mutations invalidate the evaluator. */
  public <T> T reuseFormulaResults(Supplier<T> execution) {
    invalidateFormulaRuntime();
    return context.formulaRuntime().reuseCachedResults(execution);
  }

  /** Resets only the in-process evaluator cache after workbook mutations. */
  void invalidateFormulaRuntime() {
    context.formulaRuntime().clearCachedResults();
  }

  /** Returns the evaluator environment facts used by formula reads and diagnostics. */
  FormulaContext formulaRuntimeContext() {
    return context.formulaRuntime().context();
  }

  /** Returns the current workbook-wide summary. */
  WorkbookSummary workbookSummary() {

    if (sheets().sheetCount() == 0) {
      return new WorkbookSummary.Empty(
          0, List.of(), names().namedRangeCount(), formulas().recalculateOnOpenEnabled());
    }
    return new WorkbookSummary.WithSheets(
        sheets().sheetCount(),
        sheets().sheetNames().stream()
            .map(dev.erst.gridgrind.core.vocabulary.SheetLabel::new)
            .toList(),
        new dev.erst.gridgrind.core.vocabulary.SheetLabel(
            SheetCollectionAdapter.activeSheetName(xssfWorkbook())),
        SheetCollectionAdapter.selectedSheetNames(xssfWorkbook()).stream()
            .map(dev.erst.gridgrind.core.vocabulary.SheetLabel::new)
            .toList(),
        names().namedRangeCount(),
        formulas().recalculateOnOpenEnabled());
  }

  /** Returns the summary facts for one sheet, including visibility and protection state. */
  SheetSummaryReport sheetSummary(String sheetName) {
    return sheets().summarizeSheet(sheetName);
  }

  /** Returns factual OOXML package-security state for the current in-memory workbook. */
  OoxmlPackageSecurityReport packageSecurity() {
    return persistence.packageSecurity();
  }

  @Override
  public void close() throws IOException {
    persistence.close();
  }

  /** Returns the receiving workbook's native serial calendar as a core value. */
  public ExcelDateSystem dateSystem() {
    return context.workbook().isDate1904()
        ? ExcelDateSystem.MAC_1904
        : ExcelDateSystem.WINDOWS_1900;
  }

  /** Returns the mutable XSSF workbook delegate used by workbook-scoped controllers. */
  public XSSFWorkbook xssfWorkbook() {
    return context.workbook();
  }

  WorkbookContext context() {
    return context;
  }

  boolean wasMutatedSinceOpenInternal() {
    return mutatedSinceOpen;
  }

  void markPackageMutated() {
    mutatedSinceOpen = true;
  }

  int requiredSheetIndex(String sheetName) {
    return SheetCollectionAdapter.requiredSheetIndex(xssfWorkbook(), sheetName);
  }
}
