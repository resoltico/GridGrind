package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.formula.NamedRangeScopeReport;
import java.io.IOException;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

/** Checks removal through a surviving document link's scoped alias chain. */
class DocumentLinkAliasRemovalTest {
  @ParameterizedTest
  @CsvSource(
      value = {"Data!$A$2|BaseTarget", "AliasTarget|BaseTarget", "Data!$A$2|INDEX(BaseTarget,1)"},
      delimiter = '|')
  @SuppressWarnings("PMD.CloseResource") // The wrapper owns and closes the native workbook.
  void protectsAnAffectedAliasChainAndAllowsUnrelatedRemoval(
      String baseFormula, String aliasFormula) throws IOException {
    try (var workbook = XssfWorkbooks.create()) {
      var nativeWorkbook = workbook.xssfWorkbook();
      nativeWorkbook.createSheet("Data").createRow(1).createCell(0).setCellValue(8);
      var look = nativeWorkbook.createSheet("Look").createRow(0).createCell(0);
      var base = nativeWorkbook.createName();
      base.setNameName("BaseTarget");
      base.setRefersToFormula("Data!$A$2");
      var alias = nativeWorkbook.createName();
      alias.setNameName("AliasTarget");
      alias.setRefersToFormula(aliasFormula);
      base.setRefersToFormula(baseFormula);
      var other = nativeWorkbook.createName();
      other.setNameName("OtherTarget");
      other.setRefersToFormula("Data!$A$1");
      var link = nativeWorkbook.getCreationHelper().createHyperlink(HyperlinkType.DOCUMENT);
      link.setAddress("AliasTarget");
      look.setHyperlink(link);
      var scope = new NamedRangeScopeReport.Workbook();

      var refusal =
          assertThrows(
              IllegalArgumentException.class,
              () -> workbook.names().deleteNamedRange("BaseTarget", scope));
      assertTrue(refusal.getMessage().contains("document hyperlink source"));
      assertEquals(baseFormula, nativeWorkbook.getName("BaseTarget").getRefersToFormula());
      assertEquals("AliasTarget", look.getHyperlink().getAddress());
      assertEquals("OtherTarget", workbook.names().deleteNamedRange("OtherTarget", scope));
    }
  }
}
