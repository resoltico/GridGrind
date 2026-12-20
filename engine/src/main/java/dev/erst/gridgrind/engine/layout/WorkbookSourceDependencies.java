package dev.erst.gridgrind.engine.layout;

import dev.erst.gridgrind.core.semantics.StoredIdentifier;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import dev.erst.gridgrind.engine.charts.ChartCaches;
import dev.erst.gridgrind.engine.conditionalformatting.ConditionalFormattingFormulaFields;
import dev.erst.gridgrind.engine.links.DocumentHyperlinkBindings;
import dev.erst.gridgrind.engine.names.DefinedSourceImpact;
import dev.erst.gridgrind.engine.pivots.PivotAdapter;
import java.util.List;
import java.util.function.Predicate;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFTable;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTWorksheetSource;

/** Preflights source removal against the consumers still present in the working workbook. */
public final class WorkbookSourceDependencies {
  private WorkbookSourceDependencies() {}

  /** Refuses removal of a name still referenced by a surviving consumer. */
  public static void requireRemovable(XssfWorkbook workbook, Name name) {
    var sourceFilename =
        workbook.persistence().sourcePath().map(path -> path.getFileName().toString());
    var aliases = new DefinedSourceImpact(workbook.xssfWorkbook(), name);
    for (var candidate : workbook.xssfWorkbook()) {
      var sheet = (XSSFSheet) candidate;
      ChartCaches.requireNameUnused(sheet, name, sourceFilename, aliases::affects);
      requireDocumentLinksUnaffected(sheet, name, aliases);
      for (var pivot : sheet.getPivotTables()) {
        var binding =
            PivotAdapter.namedWorksheetSource(pivot)
                .flatMap(source -> PivotAdapter.bindDefinedSource(workbook.xssfWorkbook(), source));
        if (binding.filter(aliases::affects).isPresent()) {
          throw new IllegalArgumentException(
              "Cannot delete the pivot source " + name.getNameName() + ".");
        }
      }
    }
    requireFormulasUnaffected(workbook, aliases, name.getNameName());
  }

  /** Refuses removal of a table still referenced by a surviving consumer. */
  public static void requireRemovable(XssfWorkbook workbook, XSSFTable table) {
    for (var candidate : workbook.xssfWorkbook()) {
      var sheet = (XSSFSheet) candidate;
      requirePivotsUnaffected(
          workbook,
          sheet,
          table.getName(),
          table.getSheetName(),
          binding ->
              binding instanceof PivotAdapter.BoundSource.Table source
                  && table.equals(source.table()));
      requireTableLinksUnaffected(sheet, table);
      ChartCaches.requireTableUnused(sheet, table.getName());
    }
    requireFormulasUnaffected(
        workbook, new DefinedSourceImpact(workbook.xssfWorkbook(), table), table.getName());
  }

  private static void requireFormulasUnaffected(
      XssfWorkbook workbook, DefinedSourceImpact impact, String removed) {
    impact.requireDefinitionsUnaffected(removed);
    for (var candidate : workbook.xssfWorkbook()) {
      var sheet = (XSSFSheet) candidate;
      int scope = workbook.xssfWorkbook().getSheetIndex(sheet);
      String sheetName = sheet.getSheetName();
      for (var row : sheet) {
        for (var nativeCell : row) {
          var cell = (XSSFCell) nativeCell;
          var formula = cell.getCTCell().getF();
          // Shared and array formulas carry their expression on the master cell.
          if (formula != null && !formula.getStringValue().isBlank()) {
            impact.requireFormulaUnaffected(
                formula.getStringValue(),
                FormulaType.CELL,
                scope,
                row.getRowNum(),
                "formula at " + sheetName + "!" + cell.getAddress(),
                removed);
          }
        }
      }
      var validations = sheet.getCTWorksheet().getDataValidations();
      if (validations != null) {
        for (var rule : validations.getDataValidationList()) {
          String consumer = "data-validation formula on " + sheetName + " " + rule.getSqref();
          if (rule.isSetFormula1()) {
            impact.requireFormulaUnaffected(
                rule.getFormula1(), FormulaType.CELL, scope, -1, consumer, removed);
          }
          if (rule.isSetFormula2()) {
            impact.requireFormulaUnaffected(
                rule.getFormula2(), FormulaType.CELL, scope, -1, consumer, removed);
          }
        }
      }
      for (var block : sheet.getCTWorksheet().getConditionalFormattingList()) {
        String consumer = "conditional-formatting formula on " + sheetName + " " + block.getSqref();
        for (var rule : block.getCfRuleList()) {
          for (String formula : rule.getFormulaList()) {
            impact.requireFormulaUnaffected(
                formula, FormulaType.CELL, scope, -1, consumer, removed);
          }
          for (var threshold : ConditionalFormattingFormulaFields.thresholds(rule)) {
            impact.requireFormulaUnaffected(
                threshold.getVal(), FormulaType.CELL, scope, -1, consumer, removed);
          }
        }
      }
    }
  }

  private static void requirePivotsUnaffected(
      XssfWorkbook workbook,
      XSSFSheet sheet,
      String name,
      @org.jspecify.annotations.Nullable String scope,
      Predicate<PivotAdapter.BoundSource> removed) {
    for (var pivot : sheet.getPivotTables()) {
      var source = PivotAdapter.namedWorksheetSource(pivot);
      if (source.isPresent()
          && potentiallyMatches(source.orElseThrow(), name, scope)
          && removed.test(
              PivotAdapter.bindNamedSource(workbook.xssfWorkbook(), source.orElseThrow()))) {
        throw new IllegalArgumentException("Cannot delete the pivot source " + name + ".");
      }
    }
  }

  private static boolean potentiallyMatches(
      CTWorksheetSource source, String name, @org.jspecify.annotations.Nullable String scope) {
    String hint = source.getSheet();
    return source.getName() != null
        && matchesStored(source.getName(), name)
        && (scope == null || hint == null || matchesStored(hint, scope));
  }

  private static void requireDocumentLinksUnaffected(
      XSSFSheet sheet, Name name, DefinedSourceImpact aliases) {
    for (var link : sheet.getHyperlinkList()) {
      var xml = link.getCTHyperlink();
      String location = xml.getLocation();
      if (link.getType() != HyperlinkType.DOCUMENT || xml.isSetId() || location == null) continue;
      if (DocumentHyperlinkBindings.definedName(sheet, location)
          .filter(aliases::affects)
          .isPresent()) {
        throw new IllegalArgumentException(
            "Cannot delete the document hyperlink source " + name.getNameName() + ".");
      }
    }
  }

  private static void requireTableLinksUnaffected(XSSFSheet sheet, XSSFTable removed) {
    for (var link : sheet.getHyperlinkList()) {
      var xml = link.getCTHyperlink();
      String location = xml.getLocation();
      if (link.getType() == HyperlinkType.DOCUMENT
          && !xml.isSetId()
          && location != null
          && matchesStored(documentSpelling(location), removed.getName())
          && DocumentHyperlinkBindings.table(sheet, location).filter(removed::equals).isPresent()) {
        throw new IllegalArgumentException(
            "Cannot delete the document hyperlink source " + removed.getName() + ".");
      }
    }
  }

  private static String documentSpelling(String location) {
    String spelling = location.substring(location.lastIndexOf('!') + 1);
    return spelling.startsWith("#") ? spelling.substring(1) : spelling;
  }

  private static boolean matchesStored(String spelling, String stored) {
    return StoredIdentifier.resolve(
            spelling, List.of(stored), java.util.function.Function.identity())
        instanceof StoredIdentifier.Resolved<?>;
  }
}
