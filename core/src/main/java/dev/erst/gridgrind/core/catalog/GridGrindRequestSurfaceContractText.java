package dev.erst.gridgrind.core.catalog;

import dev.erst.gridgrind.core.limits.Limit;
import dev.erst.gridgrind.core.model.chart.ChartPlotSpec;
import dev.erst.gridgrind.core.model.formula.FormulaEnvironmentSpec;
import dev.erst.gridgrind.core.model.value.HyperlinkTarget;
import dev.erst.gridgrind.core.plan.ExecutionPolicySpec;
import dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookPersistence;
import dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookSource;
import java.util.List;

/** Request size, workbook security and step semantics shared by public contract surfaces. */
@dev.erst.gridgrind.core.limits.EnforcesLimit({
  dev.erst.gridgrind.core.limits.Limit.ID_REQUEST_JSON_SIZE
})
public final class GridGrindRequestSurfaceContractText {

  private GridGrindRequestSurfaceContractText() {}

  /** Describes the host-independent execution-root rule for authored relative paths. */
  public static String requestOwnedPathResolutionSummary() {
    return "Relative request-owned paths resolve from the explicit execution root supplied by the host.";
  }

  /** Stable wording for encrypted OOXML plaintext temp ownership. */
  public static String encryptedWorkbookTempSecuritySummary() {
    return "Encrypted OOXML plaintext temp workbooks always stay in one private OS temporary"
        + " directory rather than the request root, execution root, or host scratch-parent"
        + " override.";
  }

  /** Maximum accepted JSON request document size in bytes. */
  public static long requestDocumentLimitBytes() {
    return Limit.REQUEST_DOCUMENT_LIMIT_BYTES;
  }

  /** Human-readable summary of the canonical JSON request document limit. */
  public static String requestDocumentLimitSummary() {
    return "request JSON must not exceed 16 MiB ("
        + Limit.REQUEST_DOCUMENT_LIMIT_BYTES
        + " bytes); use UTF8_FILE, FILE, or STANDARD_INPUT sources for large authored payloads.";
  }

  /** One stable product-owned message for oversized JSON request payloads. */
  public static String requestDocumentTooLargeMessage() {
    return "Request JSON exceeds the maximum size of 16 MiB ("
        + Limit.REQUEST_DOCUMENT_LIMIT_BYTES
        + " bytes); move large authored payloads into UTF8_FILE, FILE, or STANDARD_INPUT"
        + " sources.";
  }

  /** One stable step-kind explanation shared by help and discovery surfaces. */
  public static String stepKindSummary() {
    return "Every authored step requires a non-blank caller-defined stepId."
        + " stepId values must be unique within steps[] and must match [A-Za-z0-9._-]+."
        + " Use MUTATION steps for workbook changes, ASSERTION steps for first-class"
        + " verification, and INSPECTION steps for factual or analytical reads."
        + " Step kind is inferred from exactly one of action, assertion, or query;"
        + " do not send step.type.";
  }

  /** Explains the shared request contract independently of transport flags. */
  public static List<String> requestGuidance() {
    var defaults = ExecutionPolicySpec.defaults();
    return List.of(
        "protocolVersion is required.",
        "Chart mutations author "
            + GridGrindContractText.humanJoin(
                GridGrindProtocolTypeNames.typeNamesByClass(ChartPlotSpec.class).values().stream()
                    .sorted()
                    .toList())
            + ". Unrelated edits preserve unsupported loaded plots.",
        "Chart title formulas and formula-backed series titles resolve to one cell, directly or through a defined name.",
        "SET_ARRAY_FORMULA authors one contiguous single-cell or multi-cell array formula group; CLEAR_ARRAY_FORMULA targets any member and removes the entire group.",
        "Failed SET_SHAPE / SET_CHART validation leaves existing drawing state unchanged and creates no partial artifacts.",
        "DATE / DATE_TIME inputs are stored as numeric serials; default VALUE readback keeps NUMBER, while the TEMPORAL facet exposes DATE / TIME / DATE_TIME semantics.",
        GridGrindInspectionContractText.formulaAuthoringLimitSummary(),
        GridGrindInspectionContractText.loadedFormulaSupportSummary(),
        "source and persistence are required.",
        variantGuidance("source", WorkbookSource.New.class),
        variantGuidance("source", WorkbookSource.ExistingFile.class),
        variantGuidance("persistence", WorkbookPersistence.None.class),
        variantGuidance("persistence", WorkbookPersistence.SaveAs.class),
        variantGuidance("persistence", WorkbookPersistence.Overwrite.class),
        HyperlinkTarget.File.RELATIVE_PATH_SUMMARY,
        "planId is optional. When omitted, the response journal omits it.",
        executionDefaultsSummary(),
        "execution.journal.level controls journal detail. "
            + defaults.effectiveJournalLevel()
            + " is the default level. NORMAL and VERBOSE include observational timings.",
        "execution.calculation controls evaluation, cache clearing and open-time recalculation."
            + " EVALUATE_TARGETS requires strategy.cells[].",
        "execution.assertionMode defaults to "
            + defaults.effectiveAssertionMode()
            + ". COLLECT evaluates every assertion after the terminal assertion phase begins."
            + " Inspections can interleave with terminal assertions.",
        "Response telemetry is split intentionally: journal.* captures execution-phase"
            + " timing and event chronology, while root persistence/calculation/warnings/"
            + "assertions/inspections carry the authoritative outcome payloads.",
        "NORMAL and VERBOSE journal timings are observational runtime telemetry and vary"
            + " between runs; assert status/category/detail, not literal timings.",
        "Source-backed text and binary fields support INLINE, UTF8_FILE or FILE, and"
            + " STANDARD_INPUT sources.",
        "An omitted formulaEnvironment uses the default missing-workbook policy "
            + FormulaEnvironmentSpec.empty().missingWorkbookPolicy()
            + " with no external workbook bindings or user-defined function toolpacks.",
        GridGrindOoxmlWriteEncryptionContractText.inputSummary(),
        "steps is required. [] represents an empty no-op plan.",
        stepKindSummary()
            + " target is a sibling field on each step; it is not nested inside"
            + " action, assertion, or query.",
        "Step order is authoritative. Mutations, assertions, and inspections may be"
            + " interleaved unless the chosen execution mode or calculation strategy"
            + " tightens the ordering contract (for example,"
            + " EVALUATE_ALL/EVALUATE_TARGETS require every MUTATION step to finish"
            + " before observation begins).");
  }

  private static String variantGuidance(String field, Class<?> type) {
    return field
        + ".type="
        + ProtocolTypeMetadataSupport.requiredTypeId(type)
        + ". "
        + ProtocolTypeMetadataSupport.summary(type);
  }

  /** Describes the actual default policy used for omitted execution fields. */
  public static String executionDefaultsSummary() {
    var defaults = ExecutionPolicySpec.defaults();
    var calculation = defaults.effectiveCalculation();
    return "An omitted execution policy uses %s, %s journaling, %s and %s assertions. The default markRecalculateOnOpen is %s."
        .formatted(
            defaults.effectiveMode().modeType(),
            defaults.effectiveJournalLevel(),
            calculation.effectiveStrategy().strategyType(),
            defaults.effectiveAssertionMode(),
            calculation.markRecalculateOnOpen());
  }
}
