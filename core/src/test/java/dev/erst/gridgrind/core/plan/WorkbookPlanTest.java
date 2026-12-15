package dev.erst.gridgrind.core.plan;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.limits.Limit;
import dev.erst.gridgrind.core.model.formula.FormulaEnvironmentSpec;
import dev.erst.gridgrind.core.model.formula.FormulaExternalWorkbookSpec;
import dev.erst.gridgrind.core.model.formula.FormulaMissingWorkbookPolicy;
import dev.erst.gridgrind.core.model.security.OoxmlOpenSecuritySpec;
import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.problem.InvalidRequestException;
import dev.erst.gridgrind.core.result.ExecutionJournalLevel;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.source.TextSourceSpec;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.PlanId;
import dev.erst.gridgrind.core.vocabulary.ProtocolVersion;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.util.ArrayList;
import java.util.List;
import java.util.Optional;
import org.junit.jupiter.api.Test;

/** Tests for the ordered step-based workbook plan contract. */
class WorkbookPlanTest {
  @Test
  void trailingDotExplainsWindowsPathBehavior() {
    assertTrue(
        assertThrows(
                dev.erst.gridgrind.core.problem.InvalidRequestException.class,
                () -> WorkbookPlan.requireXlsxWorkbookPath("output.xlsx."))
            .getMessage()
            .contains("Windows strips a trailing dot"));
  }

  @Test
  void standardFactoryBuildsDefaultSectionsAndRejectsNullSteps() {
    WorkbookPlan plan =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());

    assertEquals(ProtocolVersion.CURRENT, plan.protocolVersion());
    assertInstanceOf(WorkbookPlan.WorkbookPersistence.None.class, plan.persistence());
    assertEquals(java.util.Optional.empty(), plan.planId());
    assertTrue(plan.execution().isDefault());
    assertTrue(plan.executionMode().isDefault());
    assertEquals(ExecutionJournalLevel.SUMMARY, plan.journalLevel());
    assertTrue(plan.formulaEnvironment().isEmpty());
    assertEquals(List.of(), plan.steps());
    assertThrows(
        NullPointerException.class,
        () ->
            new WorkbookPlan(
                ProtocolVersion.CURRENT,
                Optional.empty(),
                new WorkbookPlan.WorkbookSource.New(),
                new WorkbookPlan.WorkbookPersistence.None(),
                ExecutionPolicySpec.defaults(),
                FormulaEnvironmentSpec.empty(),
                null));
  }

  @Test
  void copiesStepsAndRejectsDuplicateStepIds() {
    WorkbookStep authoredStep =
        new MutationStep(
            new StepId("ensure-budget"),
            new SheetSelector.ByName(new SheetName("Budget")),
            new WorkbookMutationAction.EnsureSheet());
    List<WorkbookStep> steps = new ArrayList<>();
    steps.add(authoredStep);
    WorkbookPlan plan =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            steps);

    steps.clear();

    assertEquals(1, plan.steps().size());
    assertEquals("ensure-budget", plan.steps().getFirst().stepId().value());
    assertThrows(UnsupportedOperationException.class, () -> plan.steps().add(authoredStep));

    IllegalArgumentException duplicateStepFailure =
        assertThrows(
            IllegalArgumentException.class,
            () ->
                WorkbookPlan.standard(
                    new WorkbookPlan.WorkbookSource.New(),
                    new WorkbookPlan.WorkbookPersistence.None(),
                    ExecutionPolicySpec.defaults(),
                    FormulaEnvironmentSpec.empty(),
                    List.of(
                        new MutationStep(
                            new StepId("duplicate"),
                            new SheetSelector.ByName(new SheetName("Budget")),
                            new WorkbookMutationAction.EnsureSheet()),
                        new InspectionStep(
                            new StepId("duplicate"),
                            new WorkbookSelector.Current(),
                            new WorkbookIntrospectionQuery.GetWorkbookSummary()))));

    assertEquals(
        "steps must not contain duplicate stepId values: duplicate",
        duplicateStepFailure.getMessage());
    assertInstanceOf(InvalidRequestException.class, duplicateStepFailure);
    assertEquals(
        Optional.of("steps[1].stepId"),
        ((InvalidRequestException) duplicateStepFailure).jsonPath());
  }

  @Test
  void existingAndSaveAsWorkbookPathsMustPointToXlsxFiles() {
    WorkbookPlan.WorkbookPersistence.SaveAs saveAs =
        new WorkbookPlan.WorkbookPersistence.SaveAs(
            "budget.xlsx", WorkbookPlan.WorkbookPersistence.IfExists.REJECT);

    assertEquals("budget.xlsx", new WorkbookPlan.WorkbookSource.ExistingFile("budget.xlsx").path());
    assertEquals("budget.xlsx", saveAs.path());
    assertEquals(WorkbookPlan.WorkbookPersistence.IfExists.REJECT, saveAs.ifExists());
    assertTrue(
        new WorkbookPlan.WorkbookSource.ExistingFile(
                "budget.xlsx",
                new OoxmlOpenSecuritySpec(Optional.of(new SecretReference("source-open"))))
            .security()
            .isPresent());
    assertTrue(
        new WorkbookPlan.WorkbookSource.ExistingFile(
                "budget.xlsx", new OoxmlOpenSecuritySpec(Optional.empty()))
            .security()
            .isEmpty());

    assertThrows(
        IllegalArgumentException.class,
        () -> new WorkbookPlan.WorkbookSource.ExistingFile("folder.with.dot/budget"));
    assertThrows(
        IllegalArgumentException.class,
        () -> new WorkbookPlan.WorkbookSource.ExistingFile("budget"));
    InvalidRequestException invalidExistingPath =
        assertThrows(
            InvalidRequestException.class,
            () -> new WorkbookPlan.WorkbookSource.ExistingFile("budget.xlsm"));
    assertThrows(
        NullPointerException.class,
        () -> new WorkbookPlan.WorkbookPersistence.SaveAs("budget.xlsx", null));
    assertThrows(
        IllegalArgumentException.class,
        () ->
            new WorkbookPlan.WorkbookPersistence.SaveAs(
                "budget.", WorkbookPlan.WorkbookPersistence.IfExists.REJECT));
    InvalidRequestException invalidSaveAsPath =
        assertThrows(
            InvalidRequestException.class,
            () ->
                new WorkbookPlan.WorkbookPersistence.SaveAs(
                    "budget.xls", WorkbookPlan.WorkbookPersistence.IfExists.REJECT));

    assertEquals(Optional.of("path"), invalidExistingPath.jsonPath());
    assertEquals(Optional.of("path"), invalidSaveAsPath.jsonPath());
  }

  @Test
  void supportsExecutionModeAndFormulaEnvironmentConstructors() {
    FormulaEnvironmentSpec formulaEnvironment =
        new FormulaEnvironmentSpec(
            List.of(new FormulaExternalWorkbookSpec("rates.xlsx", "tmp/rates.xlsx")),
            FormulaMissingWorkbookPolicy.USE_CACHED_VALUE,
            List.of());
    WorkbookPlan plan =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.ExistingFile("budget.xlsx"),
            new WorkbookPlan.WorkbookPersistence.None(),
            ExecutionPolicySpec.mode(ExecutionModeSpec.eventRead()),
            formulaEnvironment,
            List.of(
                new MutationStep(
                    new StepId("set-cell"),
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(new CellValueSpec.Text(text("Owner"))))));

    assertInstanceOf(ExecutionModeSpec.EventRead.class, plan.executionMode());
    assertInstanceOf(ExecutionModeSpec.EventRead.class, plan.effectiveExecutionMode());
    assertEquals(formulaEnvironment, plan.formulaEnvironment());
    assertEquals("set-cell", plan.steps().getFirst().stepId().value());
    assertThrows(
        NullPointerException.class,
        () ->
            new WorkbookPlan(
                ProtocolVersion.CURRENT,
                Optional.empty(),
                new WorkbookPlan.WorkbookSource.New(),
                new WorkbookPlan.WorkbookPersistence.None(),
                null,
                formulaEnvironment,
                List.of()));
  }

  @Test
  void supportsExplicitPlanIdAndExecutionJournalPolicy() {
    WorkbookPlan plan =
        WorkbookPlan.identified(
            ProtocolVersion.CURRENT,
            new PlanId("budget-audit"),
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            ExecutionPolicySpec.modeAndJournal(
                ExecutionModeSpec.fullXssf(),
                new ExecutionJournalSpec(ExecutionJournalLevel.VERBOSE)),
            FormulaEnvironmentSpec.empty(),
            List.of());

    assertEquals("budget-audit", plan.planId().orElseThrow().value());
    assertEquals(ExecutionJournalLevel.VERBOSE, plan.journalLevel());
    assertEquals(ExecutionJournalLevel.VERBOSE, plan.execution().journal().level());
    assertInstanceOf(ExecutionModeSpec.FullXssf.class, plan.effectiveExecutionMode());
    assertEquals(
        "planId must not be blank",
        assertThrows(
                IllegalArgumentException.class,
                () ->
                    WorkbookPlan.identified(
                        ProtocolVersion.CURRENT,
                        new PlanId(" "),
                        new WorkbookPlan.WorkbookSource.New(),
                        new WorkbookPlan.WorkbookPersistence.None(),
                        ExecutionPolicySpec.defaults(),
                        FormulaEnvironmentSpec.empty(),
                        List.of()))
            .getMessage());
  }

  @Test
  void supportsExecutionPolicyConstructorAndDefaultEffectiveExecution() {
    ExecutionPolicySpec executionPolicy =
        ExecutionPolicySpec.modeAndJournal(
            ExecutionModeSpec.eventRead(), new ExecutionJournalSpec(ExecutionJournalLevel.SUMMARY));
    WorkbookPlan explicitPlan =
        new WorkbookPlan(
            ProtocolVersion.CURRENT,
            Optional.empty(),
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            executionPolicy,
            FormulaEnvironmentSpec.empty(),
            List.of());
    WorkbookPlan defaultPlan =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());
    assertThrows(
        NullPointerException.class,
        () ->
            new WorkbookPlan(
                ProtocolVersion.CURRENT,
                Optional.empty(),
                new WorkbookPlan.WorkbookSource.New(),
                new WorkbookPlan.WorkbookPersistence.None(),
                null,
                null,
                List.of()));

    assertEquals(executionPolicy, explicitPlan.execution());
    assertEquals(ExecutionJournalLevel.SUMMARY, explicitPlan.journalLevel());
    assertInstanceOf(ExecutionModeSpec.EventRead.class, explicitPlan.executionMode());
    assertEquals(
        ExecutionJournalLevel.SUMMARY, defaultPlan.effectiveExecution().effectiveJournalLevel());
    assertInstanceOf(ExecutionModeSpec.FullXssf.class, defaultPlan.effectiveExecutionMode());
    assertThrows(
        NullPointerException.class,
        () ->
            new WorkbookPlan(
                ProtocolVersion.CURRENT,
                Optional.empty(),
                new WorkbookPlan.WorkbookSource.New(),
                new WorkbookPlan.WorkbookPersistence.None(),
                ExecutionPolicySpec.defaults(),
                null,
                List.of()));
  }

  @Test
  void separatesMutationAssertionAndInspectionViewsAndValidatesWorkbookPaths() {
    WorkbookPlan plan =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.ExistingFile("budget.xlsx"),
            new WorkbookPlan.WorkbookPersistence.SaveAs(
                "report.xlsx", WorkbookPlan.WorkbookPersistence.IfExists.REJECT),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of(
                new MutationStep(
                    new StepId("set-cell"),
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(new CellValueSpec.Text(text("Owner")))),
                new AssertionStep(
                    new StepId("assert-cell"),
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellAssertion.Value(
                        new dev.erst.gridgrind.core.model.value.CellValue.Text("Owner"))),
                new InspectionStep(
                    new StepId("summary"),
                    new WorkbookSelector.Current(),
                    new WorkbookIntrospectionQuery.GetWorkbookSummary())));

    assertEquals(1, plan.stepPartition().mutations().size());
    assertEquals(1, plan.stepPartition().assertions().size());
    assertEquals(1, plan.stepPartition().inspections().size());
    assertEquals("set-cell", plan.stepPartition().mutations().getFirst().stepId().value());
    assertEquals("assert-cell", plan.stepPartition().assertions().getFirst().stepId().value());
    assertEquals("summary", plan.stepPartition().inspections().getFirst().stepId().value());
    InvalidRequestException nullStepFailure =
        assertThrows(
            InvalidRequestException.class,
            () ->
                WorkbookPlan.standard(
                    new WorkbookPlan.WorkbookSource.New(),
                    new WorkbookPlan.WorkbookPersistence.None(),
                    ExecutionPolicySpec.defaults(),
                    FormulaEnvironmentSpec.empty(),
                    java.util.Arrays.asList(
                        new MutationStep(
                            new StepId("ok"),
                            new WorkbookSelector.Current(),
                            new WorkbookMutationAction.ClearWorkbookProtection()),
                        null)));
    assertEquals("steps must not contain nulls", nullStepFailure.getMessage());
    assertEquals(Optional.of("steps[1]"), nullStepFailure.jsonPath());
    assertTrue(
        assertThrows(
                IllegalArgumentException.class,
                () -> new WorkbookPlan.WorkbookSource.ExistingFile(" "))
            .getMessage()
            .startsWith("path "));
  }

  @Test
  void rejectsStepCountExceedingMaximum() {
    List<WorkbookStep> manySteps = new ArrayList<>();
    for (int i = 0; i <= Limit.MAX_STEPS; i++) {
      manySteps.add(
          new MutationStep(
              new StepId("step-" + i),
              new SheetSelector.ByName(new SheetName("Sheet1")),
              new WorkbookMutationAction.EnsureSheet()));
    }

    IllegalArgumentException failure =
        assertThrows(
            IllegalArgumentException.class,
            () ->
                WorkbookPlan.standard(
                    new WorkbookPlan.WorkbookSource.New(),
                    new WorkbookPlan.WorkbookPersistence.None(),
                    ExecutionPolicySpec.defaults(),
                    FormulaEnvironmentSpec.empty(),
                    manySteps));
    assertTrue(failure.getMessage().contains(String.valueOf(Limit.MAX_STEPS)));
  }

  private static TextSourceSpec text(String value) {
    return TextSourceSpec.inline(value);
  }
}
