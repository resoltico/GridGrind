package dev.erst.gridgrind.engine.conditionalformatting;

import java.util.List;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCfRule;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCfvo;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STCfvoType;

/** Provides the formula-bearing thresholds of worksheet conditional-formatting rules. */
public final class ConditionalFormattingFormulaFields {
  private ConditionalFormattingFormulaFields() {}

  /** Returns stored conditional-formatting thresholds whose values are formulas. */
  public static List<CTCfvo> thresholds(CTCfRule rule) {
    var thresholds =
        switch (rule) {
          case CTCfRule value when value.isSetColorScale() -> value.getColorScale().getCfvoList();
          case CTCfRule value when value.isSetDataBar() -> value.getDataBar().getCfvoList();
          case CTCfRule value when value.isSetIconSet() -> value.getIconSet().getCfvoList();
          default -> List.<CTCfvo>of();
        };
    return thresholds.stream()
        .filter(value -> value.getVal() != null && value.getType() == STCfvoType.FORMULA)
        .toList();
  }
}
