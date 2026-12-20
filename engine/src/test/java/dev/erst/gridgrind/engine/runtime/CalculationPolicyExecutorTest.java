package dev.erst.gridgrind.engine.runtime;

import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.calculateAll;
import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.calculateAllAndMarkRecalculateOnOpen;
import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.calculateTargets;
import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.clearFormulaCaches;
import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.deferCalculation;
import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.markRecalculateOnOpen;
import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.requireEvaluation;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.formula.CalculationExecutionStatus;
import dev.erst.gridgrind.core.model.formula.CalculationPolicySpec;
import dev.erst.gridgrind.core.model.formula.CalculationReport;
import dev.erst.gridgrind.core.model.formula.CalculationStrategySpec;
import dev.erst.gridgrind.core.model.formula.FormulaCapabilityKind;
import dev.erst.gridgrind.core.model.formula.FormulaCellTarget;
import dev.erst.gridgrind.core.model.formula.ResolvedFormula;
import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbooks;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.FileSystem;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Iterator;
import java.util.List;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

/** Direct unit coverage for Phase 6 calculation-policy execution helpers. */
class CalculationPolicyExecutorTest {
  @Test
  void normalizesPoliciesAndExposesModeGuards() {
    CalculationPolicySpec normalized = CalculationPolicyExecutor.normalize(null);

    assertTrue(normalized.isDefault());
    assertTrue(CalculationPolicyExecutor.allowsEventRead(null));
    assertFalse(CalculationPolicyExecutor.allowsEventRead(calculateAll()));
    assertTrue(CalculationPolicyExecutor.allowsStreamingWrite(markRecalculateOnOpen()));
    assertFalse(CalculationPolicyExecutor.allowsEventRead(markRecalculateOnOpen()));
    assertFalse(CalculationPolicyExecutor.allowsStreamingWrite(calculateAll()));
    assertFalse(CalculationPolicyExecutor.requiresMutationPrefix(null));
    assertFalse(CalculationPolicyExecutor.requiresMutationPrefix(deferCalculation()));
    assertTrue(CalculationPolicyExecutor.requiresMutationPrefix(clearFormulaCaches()));
    assertTrue(
        CalculationPolicyExecutor.requiresMutationPrefix(
            calculateTargets(
                new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                    new SheetName("Budget"), new CellAddress("B1")))));

    CalculationReport report =
        CalculationPolicyExecutor.notRequestedReport(markRecalculateOnOpen());
    assertTrue(report.policy().orElseThrow().markRecalculateOnOpen());
    assertEquals(CalculationExecutionStatus.NOT_REQUESTED, report.execution().status());
    assertTrue(report.preflight().isEmpty());
  }

  @Test
  void evaluatesAndReadsLongFormulaChain() throws Exception {
    int length = 5_000;
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      var cells = workbook.getOrCreateSheet("Chain").cells();
      cells.setCell(new CellAddress("A1"), new CellValueSpec.NumberValue(1.0));
      for (int row = 2; row <= length; row++) {
        addFormulaLink(cells, row);
      }

      CalculationPolicySpec policy = calculateAll();
      var preflight = CalculationPolicyExecutor.preflight(workbook, policy);
      assertTrue(preflight.failure().isEmpty());
      var execution = CalculationPolicyExecutor.execute(workbook, policy, preflight, false);

      assertEquals(CalculationExecutionStatus.SUCCEEDED, execution.report().status());
      assertEquals(length - 1, execution.report().evaluatedFormulaCount());
      var end = new CellAddress("A" + length);
      assertEquals(
          (double) length,
          workbook.reuseFormulaResults(() -> {
            workbook.formulas().evaluateAll();
            return cells.number(end);
          }));
    }
  }

  private static void addFormulaLink(dev.erst.gridgrind.engine.cells.CellsAdapter cells, int row) {
    cells.setCell(new CellAddress("A" + row), new ResolvedFormula("A" + (row - 1) + "+1"));
  }

  @Test
  void preflightAndExecutionSucceedForSupportedPolicies() throws Exception {
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      CalculationPolicyExecutor.PreflightOutcome notRequested =
          CalculationPolicyExecutor.preflight(workbook, null);
      CalculationPolicyExecutor.PreflightOutcome clearCachesOnly =
          CalculationPolicyExecutor.preflight(workbook, clearFormulaCaches());

      assertTrue(notRequested.report().isEmpty());
      assertEquals(0, notRequested.evaluationTargetCount());
      assertTrue(clearCachesOnly.report().isEmpty());
    }

    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      CalculationPolicyExecutor.ExecutionOutcome doNotCalculate =
          CalculationPolicyExecutor.execute(
              workbook,
              CalculationPolicySpec.defaults(),
              CalculationPolicyExecutor.PreflightOutcome.empty(),
              false);

      assertEquals(CalculationExecutionStatus.NOT_REQUESTED, doNotCalculate.report().status());
      assertFalse(doNotCalculate.report().markRecalculateOnOpenApplied());
    }

    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Budget");
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("A1"),
              new dev.erst.gridgrind.core.model.value.CellValueSpec.NumberValue(2.0d));
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("B1"),
              new ResolvedFormula("A1*2"));
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("C1"),
              new ResolvedFormula("A1*3"));

      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, requireEvaluation());
      CalculationPolicyExecutor.ExecutionOutcome execution =
          CalculationPolicyExecutor.execute(
              workbook, calculateAllAndMarkRecalculateOnOpen(), preflight, false);

      assertTrue(preflight.failure().isEmpty());
      assertEquals(CalculationReport.Scope.WORKBOOK, preflight.report().orElseThrow().scope());
      assertEquals(2, preflight.evaluationTargetCount());
      assertTrue(execution.failure().isEmpty());
      assertEquals(CalculationExecutionStatus.SUCCEEDED, execution.report().status());
      assertEquals(2, execution.report().evaluatedFormulaCount());
      assertTrue(execution.report().markRecalculateOnOpenApplied());
      assertTrue(workbook.formulas().recalculateOnOpenEnabled());
    }

    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Budget");
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("A1"),
              new dev.erst.gridgrind.core.model.value.CellValueSpec.NumberValue(5.0d));
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("B1"),
              new ResolvedFormula("A1*2"));

      CalculationPolicySpec targeted =
          calculateTargets(
              new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                  new SheetName("Budget"), new CellAddress("B1")));
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, targeted);
      CalculationPolicyExecutor.ExecutionOutcome execution =
          CalculationPolicyExecutor.execute(workbook, targeted, preflight, false);

      assertTrue(preflight.failure().isEmpty());
      assertEquals(CalculationReport.Scope.TARGETS, preflight.report().orElseThrow().scope());
      assertEquals(1, execution.report().evaluatedFormulaCount());
      assertFalse(execution.report().markRecalculateOnOpenApplied());
    }

    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Budget");
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("A1"),
              new dev.erst.gridgrind.core.model.value.CellValueSpec.NumberValue(2.0d));
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("B1"),
              new ResolvedFormula("A1*2"));
      workbook.formulas().evaluateAll();

      CalculationPolicyExecutor.ExecutionOutcome clearCaches =
          CalculationPolicyExecutor.execute(
              workbook,
              new CalculationPolicySpec(new CalculationStrategySpec.ClearCachesOnly(), true),
              CalculationPolicyExecutor.PreflightOutcome.empty(),
              false);
      CalculationPolicyExecutor.ExecutionOutcome markOnly =
          CalculationPolicyExecutor.execute(
              workbook,
              markRecalculateOnOpen(),
              CalculationPolicyExecutor.PreflightOutcome.empty(),
              false);

      assertTrue(clearCaches.report().cachesCleared());
      assertTrue(clearCaches.report().markRecalculateOnOpenApplied());
      assertEquals(CalculationExecutionStatus.DEFERRED, markOnly.report().status());
      assertTrue(markOnly.report().markRecalculateOnOpenApplied());
    }

    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      workbook.getOrCreateSheet("Budget");
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("A1"),
              new dev.erst.gridgrind.core.model.value.CellValueSpec.NumberValue(5.0d));
      workbook
          .sheet("Budget")
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("B1"),
              new ResolvedFormula("A1*2"));

      CalculationPolicySpec targetedAndMarked =
          new CalculationPolicySpec(
              new CalculationStrategySpec.EvaluateTargets(
                  List.of(
                      new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                          new SheetName("Budget"), new CellAddress("B1")))),
              true);
      CalculationPolicyExecutor.ExecutionOutcome execution =
          CalculationPolicyExecutor.execute(
              workbook,
              targetedAndMarked,
              CalculationPolicyExecutor.preflight(workbook, targetedAndMarked),
              false);

      assertEquals(CalculationExecutionStatus.SUCCEEDED, execution.report().status());
      assertTrue(execution.report().markRecalculateOnOpenApplied());
    }
  }

  @Test
  void preflightAndExecutionFailuresCarryClassificationAndValidation() throws Exception {
    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createMixedFailureWorkbook())) {
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, requireEvaluation());

      assertEquals(GridGrindProblemCode.INVALID_FORMULA, preflight.failure().orElseThrow().code());
      assertEquals(1, preflight.report().orElseThrow().summary().evaluableNowCount());
      assertEquals(1, preflight.report().orElseThrow().summary().unevaluableNowCount());
      assertEquals(1, preflight.report().orElseThrow().summary().unparseableByPoiCount());
    }

    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createInvalidFormulaWorkbook())) {
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, requireEvaluation());
      var targeted =
          calculateTargets(
              new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                  new SheetName("Budget"), new CellAddress("B1")));
      var targetPreflight = CalculationPolicyExecutor.preflight(workbook, targeted);

      assertEquals(GridGrindProblemCode.INVALID_FORMULA, preflight.failure().orElseThrow().code());
      assertEquals(
          CalculationPolicyExecutor.Phase.PREFLIGHT, preflight.failure().orElseThrow().phase());
      assertEquals("Budget", preflight.failure().orElseThrow().sheetName());
      assertEquals("B1", preflight.failure().orElseThrow().address());
      assertEquals("SUM(", preflight.failure().orElseThrow().formula());
      assertEquals(1, preflight.report().orElseThrow().summary().unparseableByPoiCount());
      assertEquals(
          GridGrindProblemCode.INVALID_FORMULA, targetPreflight.failure().orElseThrow().code());
      assertEquals(
          CalculationPolicyExecutor.Phase.PREFLIGHT,
          targetPreflight.failure().orElseThrow().phase());
    }

    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createMissingExternalWorkbook())) {
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, requireEvaluation());

      assertEquals(
          GridGrindProblemCode.MISSING_EXTERNAL_WORKBOOK, preflight.failure().orElseThrow().code());
      assertEquals(1, preflight.report().orElseThrow().summary().unevaluableNowCount());
    }

    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createUdfFormulaWorkbook())) {
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, requireEvaluation());

      assertEquals(
          GridGrindProblemCode.UNREGISTERED_USER_DEFINED_FUNCTION,
          preflight.failure().orElseThrow().code());
      assertTrue(preflight.failure().orElseThrow().message().contains("DOUBLE"));
    }

    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createUnsupportedFormulaWorkbook())) {
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, requireEvaluation());
      CalculationPolicyExecutor.ExecutionOutcome execution =
          CalculationPolicyExecutor.execute(workbook, requireEvaluation(), preflight, false);

      assertEquals(
          GridGrindProblemCode.UNSUPPORTED_FORMULA, preflight.failure().orElseThrow().code());
      assertEquals(CalculationExecutionStatus.FAILED, execution.report().status());
      assertEquals(
          CalculationPolicyExecutor.Phase.EXECUTION, execution.failure().orElseThrow().phase());
      assertNotNull(execution.failure().orElseThrow().exception());
      assertTrue(execution.report().message().orElseThrow().contains("APP.TITLE"));
    }

    try (XssfWorkbook workbook = failingClearCachesWorkbook()) {
      CalculationPolicyExecutor.ExecutionOutcome clearCachesFailure =
          CalculationPolicyExecutor.execute(
              workbook,
              clearFormulaCaches(),
              CalculationPolicyExecutor.PreflightOutcome.empty(),
              false);

      assertEquals(CalculationExecutionStatus.FAILED, clearCachesFailure.report().status());
      assertEquals(
          CalculationPolicyExecutor.Phase.EXECUTION,
          clearCachesFailure.failure().orElseThrow().phase());
      assertTrue(
          clearCachesFailure.report().message().orElseThrow().contains("clear caches failed"));
    }

    assertEquals(
        "evaluationTargetCount must be >= 0",
        assertThrows(
                IllegalArgumentException.class,
                () ->
                    new CalculationPolicyExecutor.PreflightOutcome(
                        null, -1, java.util.Optional.empty(), null))
            .getMessage());
    assertEquals(
        "report must not be null",
        assertThrows(
                NullPointerException.class,
                () -> new CalculationPolicyExecutor.ExecutionOutcome(null, null))
            .getMessage());
    assertEquals(
        "phase must not be null",
        assertThrows(
                NullPointerException.class,
                () ->
                    new CalculationPolicyExecutor.FailureDetail(
                        GridGrindProblemCode.INVALID_FORMULA,
                        null,
                        "Budget",
                        "B1",
                        "SUM(",
                        "bad",
                        null))
            .getMessage());
    assertEquals(
        "code or exception must be present",
        assertThrows(
                IllegalArgumentException.class,
                () ->
                    new CalculationPolicyExecutor.FailureDetail(
                        null,
                        CalculationPolicyExecutor.Phase.PREFLIGHT,
                        null,
                        null,
                        null,
                        "bad",
                        null))
            .getMessage());
    assertEquals(
        "message must not be blank",
        assertThrows(
                IllegalArgumentException.class,
                () ->
                    new CalculationPolicyExecutor.FailureDetail(
                        GridGrindProblemCode.INVALID_FORMULA,
                        CalculationPolicyExecutor.Phase.PREFLIGHT,
                        null,
                        null,
                        null,
                        " ",
                        null))
            .getMessage());
    assertInstanceOf(
        RuntimeException.class,
        new CalculationPolicyExecutor.FailureDetail(
                CalculationPolicyExecutor.Phase.EXECUTION, new RuntimeException("boom"))
            .exception());
  }

  @Test
  void strictEvaluationPreflightRefusesUnevaluableFormulas() throws Exception {
    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createUnsupportedFormulaWorkbook())) {
      var policy = new CalculationPolicySpec(new CalculationStrategySpec.EvaluateAll(), true);
      var preflight = CalculationPolicyExecutor.preflight(workbook, policy);
      assertTrue(preflight.failure().isPresent());

      assertFalse(workbook.formulas().recalculateOnOpenEnabled());
    }
  }

  @Test
  void deferredCalculationReportsCapabilitiesWithoutEvaluating() throws Exception {
    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createUnsupportedFormulaWorkbook())) {
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, deferCalculation());
      CalculationPolicyExecutor.ExecutionOutcome execution =
          CalculationPolicyExecutor.execute(workbook, deferCalculation(), preflight, false);

      assertTrue(preflight.failure().isEmpty());

      assertEquals(CalculationExecutionStatus.DEFERRED, execution.report().status());
      assertTrue(execution.failure().isEmpty());

      CalculationPolicyExecutor.ExecutionOutcome markedExecution =
          CalculationPolicyExecutor.execute(
              workbook,
              new CalculationPolicySpec(new CalculationStrategySpec.DeferredCalculation(), true),
              preflight,
              false);
      assertEquals(CalculationExecutionStatus.DEFERRED, markedExecution.report().status());
      assertTrue(markedExecution.report().markRecalculateOnOpenApplied());
    }
  }

  @Test
  void targetedEvaluationPreflightRefusesAnUnevaluableTarget() throws Exception {
    try (XssfWorkbook workbook =
        ExecutionContextFixtureSupport.openWorkbook(createUnsupportedFormulaWorkbook())) {
      CalculationPolicySpec targeted =
          calculateTargets(
              new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                  new SheetName("Ops"), new CellAddress("A1")));
      CalculationPolicyExecutor.PreflightOutcome preflight =
          CalculationPolicyExecutor.preflight(workbook, targeted);
      assertTrue(preflight.failure().isPresent());
      assertEquals(1, preflight.report().orElseThrow().summary().unevaluableNowCount());
      assertFalse(workbook.formulas().recalculateOnOpenEnabled());
    }
  }

  @Test
  void circularReferencesBlockRequiredEvaluationAndRemainLenientForOtherStrategies()
      throws Exception {
    try (XssfWorkbook workbook = XssfWorkbooks.create()) {
      var sheet = workbook.getOrCreateSheet("Budget");
      sheet
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("A1"),
              new ResolvedFormula("A1+1"));
      sheet
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("B1"),
              new ResolvedFormula("C1+1"));
      sheet
          .cells()
          .setCell(
              new dev.erst.gridgrind.core.vocabulary.CellAddress("C1"),
              new ResolvedFormula("B1+1"));

      CalculationPolicySpec doNotCalculate = CalculationPolicySpec.defaults();
      CalculationPolicySpec deferred = deferCalculation();
      CalculationPolicySpec clearCaches = clearFormulaCaches();
      CalculationPolicySpec evaluateAll = calculateAll();
      CalculationPolicySpec evaluateTargets =
          calculateTargets(
              new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                  new SheetName("Budget"), new CellAddress("A1")));
      CalculationPolicySpec requireEvaluation = requireEvaluation();

      assertTrue(CalculationPolicyExecutor.preflight(workbook, doNotCalculate).report().isEmpty());
      assertTrue(CalculationPolicyExecutor.preflight(workbook, clearCaches).report().isEmpty());

      CalculationPolicyExecutor.PreflightOutcome deferredPreflight =
          CalculationPolicyExecutor.preflight(workbook, deferred);
      CalculationPolicyExecutor.PreflightOutcome allPreflight =
          CalculationPolicyExecutor.preflight(workbook, evaluateAll);
      CalculationPolicyExecutor.PreflightOutcome targetPreflight =
          CalculationPolicyExecutor.preflight(workbook, evaluateTargets);
      CalculationPolicyExecutor.PreflightOutcome requiredPreflight =
          CalculationPolicyExecutor.preflight(workbook, requireEvaluation);

      assertTrue(deferredPreflight.failure().isEmpty());

      assertTrue(allPreflight.failure().isPresent());

      assertEquals(
          GridGrindProblemCode.CIRCULAR_FORMULA_REFERENCE,
          targetPreflight.failure().orElseThrow().code());

      assertEquals(
          GridGrindProblemCode.CIRCULAR_FORMULA_REFERENCE,
          requiredPreflight.failure().orElseThrow().code());
      assertEquals(3, requiredPreflight.report().orElseThrow().summary().unevaluableNowCount());

      assertEquals(
          CalculationExecutionStatus.NOT_REQUESTED,
          CalculationPolicyExecutor.execute(
                  workbook,
                  doNotCalculate,
                  CalculationPolicyExecutor.PreflightOutcome.empty(),
                  false)
              .report()
              .status());
      assertEquals(
          CalculationExecutionStatus.DEFERRED,
          CalculationPolicyExecutor.execute(workbook, deferred, deferredPreflight, false)
              .report()
              .status());
      assertEquals(
          CalculationExecutionStatus.SUCCEEDED,
          CalculationPolicyExecutor.execute(
                  workbook, clearCaches, CalculationPolicyExecutor.PreflightOutcome.empty(), false)
              .report()
              .status());
    }
  }

  @Test
  void aggregatesCapabilityCountsAndPreservesFailureSeverityOrder() {
    CalculationReport.FormulaCapability evaluable =
        new CalculationReport.FormulaCapability(
            new FormulaCellTarget(new SheetName("Budget"), new CellAddress("A1")),
            "1+1",
            FormulaCapabilityKind.EVALUABLE_NOW,
            java.util.Optional.empty(),
            java.util.Optional.empty());
    CalculationReport.FormulaCapability missingExternal =
        new CalculationReport.FormulaCapability(
            new FormulaCellTarget(new SheetName("Budget"), new CellAddress("B1")),
            "[Rates.xlsx]Sheet1!A1",
            FormulaCapabilityKind.UNEVALUABLE_NOW,
            java.util.Optional.of(GridGrindProblemCode.MISSING_EXTERNAL_WORKBOOK),
            java.util.Optional.of("missing"));
    CalculationReport.FormulaCapability circular =
        new CalculationReport.FormulaCapability(
            new FormulaCellTarget(new SheetName("Budget"), new CellAddress("B2")),
            "B2+1",
            FormulaCapabilityKind.UNEVALUABLE_NOW,
            java.util.Optional.of(GridGrindProblemCode.CIRCULAR_FORMULA_REFERENCE),
            java.util.Optional.of("circular"));
    CalculationReport.FormulaCapability unregistered =
        new CalculationReport.FormulaCapability(
            new FormulaCellTarget(new SheetName("Budget"), new CellAddress("C1")),
            "DOUBLE(A1)",
            FormulaCapabilityKind.UNEVALUABLE_NOW,
            java.util.Optional.of(GridGrindProblemCode.UNREGISTERED_USER_DEFINED_FUNCTION),
            java.util.Optional.of("unregistered"));
    CalculationReport.FormulaCapability unsupported =
        new CalculationReport.FormulaCapability(
            new FormulaCellTarget(new SheetName("Budget"), new CellAddress("D1")),
            "APP.TITLE()",
            FormulaCapabilityKind.UNEVALUABLE_NOW,
            java.util.Optional.of(GridGrindProblemCode.UNSUPPORTED_FORMULA),
            java.util.Optional.of("unsupported"));
    CalculationReport.FormulaCapability invalid =
        new CalculationReport.FormulaCapability(
            new FormulaCellTarget(new SheetName("Budget"), new CellAddress("E1")),
            "SUM(",
            FormulaCapabilityKind.UNPARSEABLE_BY_POI,
            java.util.Optional.of(GridGrindProblemCode.INVALID_FORMULA),
            java.util.Optional.of("invalid"));

    CalculationReport.Summary summary =
        CalculationCapabilities.summaryFor(List.of(evaluable, circular, invalid));
    assertEquals(1, summary.evaluableNowCount());
    assertEquals(1, summary.unevaluableNowCount());
    assertEquals(1, summary.unparseableByPoiCount());
    assertEquals(0, CalculationCapabilities.severityRank(invalid));
    assertEquals(1, CalculationCapabilities.severityRank(circular));
    assertEquals(2, CalculationCapabilities.severityRank(missingExternal));
    assertEquals(3, CalculationCapabilities.severityRank(unregistered));
    assertEquals(4, CalculationCapabilities.severityRank(unsupported));
  }

  private static Path createMissingExternalWorkbook() throws IOException {
    Path directory = Files.createTempDirectory("gridgrind-calculation-external-");
    Path referencedWorkbookPath = directory.resolve("referenced.xlsx");
    Path workbookPath = directory.resolve("external.xlsx");

    try (XSSFWorkbook referencedWorkbook = new XSSFWorkbook()) {
      referencedWorkbook.createSheet("Rates").createRow(0).createCell(0).setCellValue(7.5d);
      try (OutputStream outputStream = Files.newOutputStream(referencedWorkbookPath)) {
        referencedWorkbook.write(outputStream);
      }
    }

    try (Workbook referencedWorkbook = WorkbookFactory.create(referencedWorkbookPath.toFile());
        XSSFWorkbook workbook = new XSSFWorkbook()) {
      workbook.linkExternalWorkbook("referenced.xlsx", referencedWorkbook);
      workbook.setCellFormulaValidation(false);
      XSSFSheet sheet = workbook.createSheet("Ops");
      sheet.createRow(0).createCell(0).setCellValue("External");
      sheet.getRow(0).createCell(1).setCellFormula("[referenced.xlsx]Rates!$A$1");
      try (OutputStream outputStream = Files.newOutputStream(workbookPath)) {
        workbook.write(outputStream);
      }
    }

    return workbookPath;
  }

  private static Path createMixedFailureWorkbook() throws IOException {
    Path workbookPath = Files.createTempFile("gridgrind-calculation-mixed-", ".xlsx");

    try (XSSFWorkbook workbook = new XSSFWorkbook()) {
      workbook.setCellFormulaValidation(false);
      XSSFSheet sheet = workbook.createSheet("Budget");
      sheet.createRow(0).createCell(0).setCellValue(2.0d);
      sheet.getRow(0).createCell(1).setCellFormula("A1*2");
      sheet.getRow(0).createCell(2).setCellFormula("APP.TITLE()");
      sheet.getRow(0).createCell(3).setCellFormula("A1*4");
      try (OutputStream outputStream = Files.newOutputStream(workbookPath)) {
        workbook.write(outputStream);
      }
    }

    try (FileSystem archive = FileSystems.newFileSystem(workbookPath, (ClassLoader) null)) {
      Path sheetXml = archive.getPath("/xl/worksheets/sheet1.xml");
      String xml = Files.readString(sheetXml, StandardCharsets.UTF_8);
      Files.writeString(
          sheetXml, xml.replace("<f>A1*2</f>", "<f>SUM(</f>"), StandardCharsets.UTF_8);
    }

    return workbookPath;
  }

  private static XssfWorkbook failingClearCachesWorkbook() {
    return instantiateWorkbook(new IteratorFailingWorkbook());
  }

  private static XssfWorkbook instantiateWorkbook(XSSFWorkbook workbook) {
    return XssfWorkbooks.wrap(workbook);
  }

  /** Workbook whose sheet iteration path fails so cache clearing can surface execution errors. */
  private static final class IteratorFailingWorkbook extends XSSFWorkbook {
    @Override
    public Iterator<Sheet> iterator() {
      throw new IllegalStateException("clear caches failed");
    }
  }

  private static Path createUdfFormulaWorkbook() throws IOException {
    Path workbookPath = Files.createTempFile("gridgrind-calculation-udf-", ".xlsx");

    try (XSSFWorkbook workbook = new XSSFWorkbook()) {
      workbook.setCellFormulaValidation(false);
      XSSFSheet sheet = workbook.createSheet("Ops");
      sheet.createRow(0).createCell(0).setCellValue(21.0d);
      sheet.getRow(0).createCell(1).setCellFormula("DOUBLE(A1)");
      try (OutputStream outputStream = Files.newOutputStream(workbookPath)) {
        workbook.write(outputStream);
      }
    }

    return workbookPath;
  }

  private static Path createUnsupportedFormulaWorkbook() throws IOException {
    Path workbookPath = Files.createTempFile("gridgrind-calculation-unsupported-", ".xlsx");

    try (XSSFWorkbook workbook = new XSSFWorkbook()) {
      workbook.setCellFormulaValidation(false);
      XSSFSheet sheet = workbook.createSheet("Ops");
      sheet.createRow(0).createCell(0).setCellFormula("APP.TITLE()");
      try (OutputStream outputStream = Files.newOutputStream(workbookPath)) {
        workbook.write(outputStream);
      }
    }

    return workbookPath;
  }

  private static Path createInvalidFormulaWorkbook() throws IOException {
    Path workbookPath = Files.createTempFile("gridgrind-calculation-invalid-", ".xlsx");

    try (XSSFWorkbook workbook = new XSSFWorkbook()) {
      XSSFSheet sheet = workbook.createSheet("Budget");
      sheet.createRow(0).createCell(0).setCellValue(2.0d);
      sheet.getRow(0).createCell(1).setCellFormula("A1*2");
      try (OutputStream outputStream = Files.newOutputStream(workbookPath)) {
        workbook.write(outputStream);
      }
    }

    try (FileSystem archive = FileSystems.newFileSystem(workbookPath, (ClassLoader) null)) {
      Path sheetXml = archive.getPath("/xl/worksheets/sheet1.xml");
      String xml = Files.readString(sheetXml, StandardCharsets.UTF_8);
      Files.writeString(
          sheetXml, xml.replace("<f>A1*2</f>", "<f>SUM(</f>"), StandardCharsets.UTF_8);
    }

    return workbookPath;
  }
}
