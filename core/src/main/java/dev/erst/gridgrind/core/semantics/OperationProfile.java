package dev.erst.gridgrind.core.semantics;

import java.util.List;

/** Shared conservative effect declarations selected explicitly by operation metadata. */
@SuppressWarnings("ImmutableEnumChecker") // Each effect list is frozen by List.copyOf.
public enum OperationProfile {
  NONE(List.of()),
  READ(List.of(OperationEffect.READ_WORKBOOK)),
  CELL_MUTATION(
      List.of(
          OperationEffect.READ_WORKBOOK,
          OperationEffect.MUTATE_WORKBOOK,
          OperationEffect.CELLS,
          OperationEffect.FORMULAS,
          OperationEffect.STYLES,
          OperationEffect.HYPERLINKS,
          OperationEffect.COMMENTS,
          OperationEffect.DRAWINGS)),
  DRAWING_MUTATION(
      List.of(
          OperationEffect.READ_WORKBOOK,
          OperationEffect.MUTATE_WORKBOOK,
          OperationEffect.CELLS,
          OperationEffect.FORMULAS,
          OperationEffect.DRAWINGS)),
  STRUCTURED_MUTATION(
      List.of(
          OperationEffect.READ_WORKBOOK,
          OperationEffect.MUTATE_WORKBOOK,
          OperationEffect.CELLS,
          OperationEffect.FORMULAS,
          OperationEffect.TABLES,
          OperationEffect.NAMED_RANGES,
          OperationEffect.DATA_VALIDATIONS,
          OperationEffect.CONDITIONAL_FORMATTING,
          OperationEffect.AUTOFILTERS,
          OperationEffect.PIVOT_TABLES,
          OperationEffect.CUSTOM_XML)),
  WORKBOOK_MUTATION(
      List.of(
          OperationEffect.READ_WORKBOOK,
          OperationEffect.MUTATE_WORKBOOK,
          OperationEffect.CELLS,
          OperationEffect.FORMULAS,
          OperationEffect.STYLES,
          OperationEffect.HYPERLINKS,
          OperationEffect.COMMENTS,
          OperationEffect.DRAWINGS,
          OperationEffect.WORKBOOK_STRUCTURE,
          OperationEffect.SHEET_STRUCTURE,
          OperationEffect.ROWS,
          OperationEffect.COLUMNS,
          OperationEffect.TABLES,
          OperationEffect.NAMED_RANGES,
          OperationEffect.DATA_VALIDATIONS,
          OperationEffect.CONDITIONAL_FORMATTING,
          OperationEffect.AUTOFILTERS,
          OperationEffect.PIVOT_TABLES,
          OperationEffect.WORKBOOK_METADATA,
          OperationEffect.WORKBOOK_SECURITY));

  private final List<OperationEffect> effects;

  OperationProfile(List<OperationEffect> effects) {
    this.effects = List.copyOf(effects);
  }

  /** Returns the immutable conservative effect set. */
  public List<OperationEffect> effects() {
    return effects;
  }
}
