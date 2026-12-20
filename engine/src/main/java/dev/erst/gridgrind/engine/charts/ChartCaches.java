package dev.erst.gridgrind.engine.charts;

import dev.erst.gridgrind.engine.charts.source.ChartSources;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.function.Consumer;
import org.apache.poi.xssf.usermodel.XSSFChart;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumRef;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTStrRef;

/** Maintains references and scalar caches of supported authored charts. */
public final class ChartCaches {
  private static final String CHART_NS =
      "declare namespace c='http://schemas.openxmlformats.org/drawingml/2006/chart'; ";

  private ChartCaches() {}

  /** Materializes or checks chart caches using the final worksheet scalars. */
  public static void process(
      XSSFSheet sheet, XSSFChart chart, Optional<String> workbookFilename, boolean verify) {
    String namePrefix =
        workbookFilename.map(name -> "'" + name.replace("'", "''") + "'!").orElse("");
    for (var reference : chart.getCTChartSpace().selectPath(CHART_NS + ".//c:numRef")) {
      numericCache(sheet, (CTNumRef) reference, namePrefix, verify);
    }
    for (var reference : chart.getCTChartSpace().selectPath(CHART_NS + ".//c:strRef")) {
      stringCache(sheet, (CTStrRef) reference, namePrefix, verify);
    }
  }

  /**
   * Rebinds proved workbook-local name references and records their imported cache contents for
   * staged verification.
   */
  public static Optional<PreservedChart> rebindSelfReferences(
      XSSFSheet sheet, XSSFChart chart, String sourceFilename, String destinationFilename) {
    var edits = new java.util.ArrayList<Runnable>();
    boolean bound = false;
    for (var formula : chart.getCTChartSpace().selectPath(CHART_NS + ".//c:f")) {
      try (var cursor = formula.newCursor()) {
        String stored = cursor.getTextValue();
        var reference = NameReference.parse(stored);
        if (!sourceFilename.equalsIgnoreCase(reference.qualifier())) continue;
        var local = boundName(sheet, reference, Optional.of(sourceFilename));
        if (local.isEmpty() || local.orElseThrow().getSheetIndex() >= 0) continue;
        bound = true;
        if (sourceFilename.equals(destinationFilename)) continue;
        requireAvailableQualifier(sheet, destinationFilename, stored);
        String replacement =
            (stored.startsWith("=") ? "=" : "")
                + "'"
                + destinationFilename.replace("'", "''")
                + "'!"
                + local.orElseThrow().getNameName();
        edits.add(() -> {
          try (var editor = formula.newCursor()) {
            editor.setTextValue(replacement);
          }
        });
      }
    }
    edits.forEach(Runnable::run);
    return bound ? Optional.of(preservationSnapshot(chart)) : Optional.empty();
  }

  /** Refuses removal of a defined name used by a chart, including unqualified local bindings. */
  public static void requireNameUnused(
      XSSFSheet sheet,
      org.apache.poi.ss.usermodel.Name removed,
      Optional<String> sourceFilename,
      java.util.function.Predicate<org.apache.poi.ss.usermodel.Name> affected) {
    var drawing = sheet.getDrawingPatriarch();
    if (drawing == null) return;
    for (var chart : drawing.getCharts()) {
      for (var formula : chart.getCTChartSpace().selectPath(CHART_NS + ".//c:f")) {
        try (var cursor = formula.newCursor()) {
          var reference = NameReference.parse(cursor.getTextValue());
          if (boundName(sheet, reference, sourceFilename).filter(affected).isPresent()) {
            throw new IllegalArgumentException(
                "Cannot delete the chart source name " + removed.getNameName() + ".");
          }
        }
      }
    }
  }

  /** Refuses removal when an imported chart refers to the table by a structured reference. */
  public static void requireTableUnused(XSSFSheet sheet, String table) {
    var drawing = sheet.getDrawingPatriarch();
    if (drawing == null) return;
    var name =
        java.util.Set.of(
            dev.erst.gridgrind.engine.formulas.FormulaReferenceScanner.referenceKey(table));
    for (var chart : drawing.getCharts()) {
      for (var formula : chart.getCTChartSpace().selectPath(CHART_NS + ".//c:f")) {
        try (var cursor = formula.newCursor()) {
          if (dev.erst.gridgrind.engine.formulas.FormulaReferenceScanner.firstHazard(
                  cursor.getTextValue(), name, false)
              == dev.erst.gridgrind.engine.formulas.FormulaReferenceScanner.Hazard.TABLE) {
            throw new IllegalArgumentException(
                "Cannot delete the chart source table " + table + ".");
          }
        }
      }
    }
  }

  @SuppressWarnings("PMD.CloseResource") // The execution owns the chart's workbook.
  private static Optional<org.apache.poi.ss.usermodel.Name> boundName(
      XSSFSheet sheet, NameReference reference, Optional<String> sourceFilename) {
    String name = reference.name();
    if (!dev.erst.gridgrind.core.vocabulary.ProtocolDefinedNameValidation.hasIdentifierSyntax(
        name)) {
      return Optional.empty();
    }
    if (reference.qualifier().isEmpty())
      return ChartSources.resolveDefinedNameReference(sheet, name);
    var workbook = sheet.getWorkbook();
    var qualifiedSheet =
        dev.erst.gridgrind.engine.backend.xssf.SheetCollectionAdapter.findSheet(
            workbook, reference.qualifier());
    var sheetName =
        qualifiedSheet.flatMap(target ->
            dev.erst.gridgrind.engine.names.NamedRangeAdapter.resolveInScope(
                workbook, name, workbook.getSheetIndex(target)));
    if (sourceFilename.filter(reference.qualifier()::equalsIgnoreCase).isEmpty()) {
      if (sheetName.isPresent() && hasExternalFilename(sheet, reference.qualifier())) {
        throw new IllegalArgumentException(
            "Cannot establish the chart name reference " + reference.original() + ".");
      }
      return sheetName;
    }

    var local =
        dev.erst.gridgrind.engine.names.NamedRangeAdapter.resolveInScope(workbook, name, -1);
    if (local.isEmpty()
        && sheetName.isPresent()
        && !hasExternalFilename(sheet, reference.qualifier())) {
      return sheetName;
    }
    if (local.isEmpty()
        || qualifiedSheet.isPresent()
        || hasExternalFilename(sheet, reference.qualifier())) {
      throw new IllegalArgumentException(
          "Cannot establish the chart name reference " + reference.original() + ".");
    }
    return local;
  }

  private static void requireAvailableQualifier(XSSFSheet sheet, String qualifier, String stored) {
    if (hasExternalFilename(sheet, qualifier)
        || dev.erst.gridgrind.engine.backend.xssf.SheetCollectionAdapter.findSheet(
                sheet.getWorkbook(), qualifier)
            .isPresent()) {
      throw new IllegalArgumentException(
          "Cannot establish the chart name reference " + stored + ".");
    }
  }

  private record NameReference(String original, String qualifier, String name) {
    static NameReference parse(String original) {
      String formula = original.startsWith("=") ? original.substring(1) : original;
      int bang = formula.lastIndexOf('!');
      if (bang < 1) return new NameReference(original, "", formula);
      String qualifier = formula.substring(0, bang);
      if (qualifier.startsWith("'") && qualifier.endsWith("'") && qualifier.length() > 1) {
        qualifier = qualifier.substring(1, qualifier.length() - 1).replace("''", "'");
      }
      return new NameReference(original, qualifier, formula.substring(bang + 1));
    }
  }

  private static boolean hasExternalFilename(XSSFSheet sheet, String filename) {
    return sheet.getWorkbook().getExternalLinksTables().stream()
        .map(org.apache.poi.xssf.model.ExternalLinksTable::getLinkedFileName)
        .filter(Objects::nonNull)
        .map(ChartCaches::externalBasename)
        .anyMatch(filename::equalsIgnoreCase);
  }

  private static String externalBasename(String linkedFile) {
    String path = linkedFile.replace('\\', '/');
    try {
      return basename(Objects.requireNonNullElse(java.net.URI.create(path).getPath(), path));
    } catch (IllegalArgumentException pathIsNotUri) {
      return basename(path);
    }
  }

  private static String basename(String path) {
    return path.substring(path.lastIndexOf('/') + 1);
  }

  /** Captures all imported chart references and caches, including unrelated series on the chart. */
  public static PreservedChart preservationSnapshot(XSSFChart chart) {
    var space = chart.getCTChartSpace();
    return new PreservedChart(
        java.util.Arrays.stream(space.selectPath(CHART_NS + ".//c:f"))
            .map(formula -> {
              try (var cursor = formula.newCursor()) {
                return cursor.getTextValue();
              }
            })
            .toList(),
        java.util.Arrays.stream(
                space.selectPath(
                    CHART_NS + ".//c:numCache | .//c:strCache | .//c:multiLvlStrCache"))
            .map(org.apache.xmlbeans.XmlObject::xmlText)
            .toList());
  }

  /** The references and imported cache data expected in a reopened chart. */
  public record PreservedChart(List<String> formulas, List<String> caches) {}

  private static void numericCache(XSSFSheet sheet, CTNumRef num, String prefix, boolean verify) {
    var source =
        ChartSources.resolveChartSource(
            sheet, definedNameFormula(sheet, num.getF(), num::setF, prefix, verify));
    if (!source.numeric()) {
      throw new IllegalArgumentException(
          "Final chart source does not contain only numeric values.");
    }
    var cache = num.isSetNumCache() ? num.getNumCache() : verify ? null : num.addNewNumCache();
    List<Double> values = source.numericValues();
    if (verify) {
      if (cache == null
          || cache.sizeOfPtArray() != values.size()
          || !cache.isSetPtCount()
          || cache.getPtCount().getVal() != values.size()) {
        throw cacheMismatch(num.getF());
      }
      for (int i = 0; i < values.size(); i++) {
        var point = cache.getPtArray(i);
        if (point.getIdx() != i || Double.parseDouble(point.getV()) != values.get(i)) {
          throw cacheMismatch(num.getF());
        }
      }
    } else {
      var writable = Objects.requireNonNull(cache);
      writable.getPtList().clear();
      var count = writable.isSetPtCount() ? writable.getPtCount() : writable.addNewPtCount();
      count.setVal(values.size());
      for (int i = 0; i < values.size(); i++) {
        var point = writable.addNewPt();
        point.setIdx(i);
        point.setV(Double.toString(values.get(i)));
      }
    }
  }

  private static void stringCache(XSSFSheet sheet, CTStrRef str, String prefix, boolean verify) {
    var source =
        ChartSources.resolveChartSource(
            sheet, definedNameFormula(sheet, str.getF(), str::setF, prefix, verify));
    var cache = str.isSetStrCache() ? str.getStrCache() : verify ? null : str.addNewStrCache();
    List<String> values = source.stringValues();
    if (verify) {
      if (cache == null
          || cache.sizeOfPtArray() != values.size()
          || !cache.isSetPtCount()
          || cache.getPtCount().getVal() != values.size()) {
        throw cacheMismatch(str.getF());
      }
      for (int i = 0; i < values.size(); i++) {
        var point = cache.getPtArray(i);
        if (point.getIdx() != i || !values.get(i).equals(point.getV()))
          throw cacheMismatch(str.getF());
      }
    } else {
      var writable = Objects.requireNonNull(cache);
      writable.getPtList().clear();
      var count = writable.isSetPtCount() ? writable.getPtCount() : writable.addNewPtCount();
      count.setVal(values.size());
      for (int i = 0; i < values.size(); i++) {
        var point = writable.addNewPt();
        point.setIdx(i);
        point.setV(values.get(i));
      }
    }
  }

  // Excel needs the workbook filename to render a workbook-scoped chart name.
  private static String definedNameFormula(
      XSSFSheet sheet, String stored, Consumer<String> write, String prefix, boolean verify) {
    if (prefix.isEmpty()) return stored;
    String candidate = stored.startsWith(prefix) ? stored.substring(prefix.length()) : stored;
    boolean workbookScope =
        ChartSources.resolveDefinedNameReference(sheet, candidate)
            .filter(name -> name.getSheetIndex() < 0)
            .isPresent();
    if (!workbookScope) return stored;
    String expected = prefix + candidate;
    if (verify) {
      if (!expected.equals(stored)) throw cacheMismatch(stored);
    } else {
      write.accept(expected);
    }
    return candidate;
  }

  private static IllegalArgumentException cacheMismatch(String formula) {
    return new IllegalArgumentException(
        "Staged chart cache disagrees with worksheet source " + formula);
  }
}
