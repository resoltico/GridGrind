package dev.erst.gridgrind.core.discovery;

import dev.erst.gridgrind.core.model.drawing.CommentSpec;
import dev.erst.gridgrind.core.model.formula.ArrayFormulaSpec;
import dev.erst.gridgrind.core.model.style.CellAlignmentPatch;
import dev.erst.gridgrind.core.model.style.CellStylePatch;
import dev.erst.gridgrind.core.plan.AnalysisAssertion;
import dev.erst.gridgrind.core.plan.CellAssertion;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.CellSelector;
import dev.erst.gridgrind.core.plan.ExecutionJournalSpec;
import dev.erst.gridgrind.core.plan.ExecutionPolicySpec;
import dev.erst.gridgrind.core.plan.InspectionAnalysisQuery;
import dev.erst.gridgrind.core.plan.InspectionSurfaceQuery;
import dev.erst.gridgrind.core.plan.SheetIntrospectionQuery;
import dev.erst.gridgrind.core.plan.WorkbookIntrospectionQuery;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.result.ExecutionJournalLevel;
import dev.erst.gridgrind.core.source.TextSourceSpec;
import dev.erst.gridgrind.core.vocabulary.AnalysisSeverity;
import dev.erst.gridgrind.core.vocabulary.ExcelHorizontalAlignment;
import dev.erst.gridgrind.core.vocabulary.ExcelVerticalAlignment;
import dev.erst.gridgrind.core.vocabulary.PlanId;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.util.Optional;

/** Generated examples for core workbook authoring, maintenance, assertions, and array formulas. */
final class WorkbookAuthoringExamples {
  private WorkbookAuthoringExamples() {}

  static WorkbookPlan budgetPlan(ExamplePathLayout paths) {
    return ExampleWorkbookPlans.plan(
        new PlanId("budget-workflow"),
        new WorkbookPlan.WorkbookSource.New(),
        ExampleWorkbookPlans.saveAs(paths.generatedWorkbook("gridgrind-budget.xlsx")),
        new dev.erst.gridgrind.core.plan.ExecutionPolicySpec(
            dev.erst.gridgrind.core.plan.ExecutionModeSpec.fullXssf(),
            dev.erst.gridgrind.core.plan.ExecutionJournalSpec.defaults(),
            new dev.erst.gridgrind.core.model.formula.CalculationPolicySpec(
                new dev.erst.gridgrind.core.model.formula.CalculationStrategySpec.EvaluateTargets(
                    java.util.List.of(
                        new dev.erst.gridgrind.core.model.formula.FormulaCellTarget(
                            new SheetName("Budget"),
                            new dev.erst.gridgrind.core.vocabulary.CellAddress("B4")))),
                false),
            dev.erst.gridgrind.core.plan.AssertionModeSpec.defaults()),
        ExampleSteps.step(
            new StepId("step-01-ensure-sheet"),
            ExampleSelectors.sheet("Budget"),
            new WorkbookMutationAction.EnsureSheet()),
        ExampleSteps.step(
            new StepId("step-02-set-range"),
            ExampleSelectors.range("Budget", "A1:C3"),
            new CellMutationAction.SetRange(
                ExampleCellValues.rows(
                    ExampleCellValues.row(
                        ExampleCellValues.text("Item"),
                        ExampleCellValues.text("Amount"),
                        ExampleCellValues.text("Billable")),
                    ExampleCellValues.row(
                        ExampleCellValues.text("Hosting"),
                        ExampleCellValues.number(49.0d),
                        ExampleCellValues.bool(true)),
                    ExampleCellValues.row(
                        ExampleCellValues.text("Domain"),
                        ExampleCellValues.number(12.0d),
                        ExampleCellValues.bool(false))))),
        ExampleSteps.step(
            new StepId("step-03-apply-header-style"),
            ExampleSelectors.range("Budget", "A1:C1"),
            new CellMutationAction.ApplyStyle(
                new CellStylePatch(
                    Optional.empty(),
                    Optional.of(
                        new CellAlignmentPatch(
                            Optional.of(true),
                            Optional.of(ExcelHorizontalAlignment.CENTER),
                            Optional.of(ExcelVerticalAlignment.CENTER),
                            Optional.empty(),
                            Optional.empty())),
                    Optional.of(
                        new dev.erst.gridgrind.core.model.style.CellFontPatch(
                            Optional.of(true),
                            Optional.empty(),
                            Optional.empty(),
                            Optional.empty(),
                            Optional.empty(),
                            Optional.empty(),
                            Optional.empty())),
                    Optional.empty(),
                    Optional.empty(),
                    Optional.empty()))),
        ExampleSteps.step(
            new StepId("step-04-apply-number-style"),
            ExampleSelectors.range("Budget", "B2:B4"),
            new CellMutationAction.ApplyStyle(
                new CellStylePatch(
                    Optional.of("#,##0.00"),
                    Optional.of(
                        new CellAlignmentPatch(
                            Optional.empty(),
                            Optional.of(ExcelHorizontalAlignment.RIGHT),
                            Optional.empty(),
                            Optional.empty(),
                            Optional.empty())),
                    Optional.empty(),
                    Optional.empty(),
                    Optional.empty(),
                    Optional.empty()))),
        ExampleSteps.step(
            new StepId("step-05-set-total-label"),
            ExampleSelectors.cell("Budget", "A4"),
            new CellMutationAction.SetCell(ExampleCellValues.text("Total"))),
        ExampleSteps.step(
            new StepId("step-06-set-total-formula"),
            ExampleSelectors.cell("Budget", "B4"),
            new CellMutationAction.SetCell(ExampleCellValues.formula("SUM(B2:B3)"))),
        ExampleSteps.step(
            new StepId("step-07-auto-size"),
            ExampleSelectors.sheet("Budget"),
            new WorkbookMutationAction.AutoSizeColumns()),
        ExampleSteps.assertStep(
            new StepId("assert-stored-total"),
            ExampleSelectors.cell("Budget", "B4"),
            new CellAssertion.StoredValue(
                new dev.erst.gridgrind.core.model.value.CellValue.NumberValue(61))),
        ExampleSteps.read(
            new StepId("workbook"),
            ExampleSelectors.workbook(),
            new WorkbookIntrospectionQuery.GetWorkbookSummary()),
        ExampleSteps.read(
            new StepId("cells"),
            ExampleSelectors.cells("Budget", "A1", "B4", "C2"),
            new SheetIntrospectionQuery.GetCells()),
        ExampleSteps.read(
            new StepId("window"),
            ExampleSelectors.window("Budget", "A1", 4, 3),
            new SheetIntrospectionQuery.GetWindow()),
        ExampleSteps.read(
            new StepId("schema"),
            ExampleSelectors.window("Budget", "A1", 4, 3),
            new InspectionSurfaceQuery.GetSheetSchema()),
        ExampleSteps.read(
            new StepId("formula-surface"),
            ExampleSelectors.sheets("Budget"),
            new InspectionSurfaceQuery.GetFormulaSurface()));
  }

  static WorkbookPlan sheetMaintenancePlan(ExamplePathLayout paths) {
    return ExampleWorkbookPlans.defaultExecutionPlan(
        new PlanId("sheet-maintenance-workflow"),
        new WorkbookPlan.WorkbookSource.New(),
        ExampleWorkbookPlans.saveAs(paths.generatedWorkbook("gridgrind-sheet-maintenance.xlsx")),
        ExampleSteps.step(
            new StepId("step-01-ensure-template"),
            ExampleSelectors.sheet("Template"),
            new WorkbookMutationAction.EnsureSheet()),
        ExampleSteps.step(
            new StepId("step-02-set-range"),
            ExampleSelectors.range("Template", "A1:B3"),
            new CellMutationAction.SetRange(
                ExampleCellValues.rows(
                    ExampleCellValues.row(
                        ExampleCellValues.text("Owner"), ExampleCellValues.text("Status")),
                    ExampleCellValues.row(
                        ExampleCellValues.text("Ada"), ExampleCellValues.text("Ready")),
                    ExampleCellValues.row(
                        ExampleCellValues.text("Lin"), ExampleCellValues.text("Review"))))),
        ExampleSteps.step(
            new StepId("step-03-set-comment"),
            ExampleSelectors.cell("Template", "A1"),
            new CellMutationAction.SetComment(
                CommentSpec.plain(
                    TextSourceSpec.inline("Template owner column"), "GridGrind", false))),
        ExampleSteps.step(
            new StepId("step-04-copy-sheet"),
            ExampleSelectors.sheet("Template"),
            new WorkbookMutationAction.CopySheet(new SheetName("Template Copy"))),
        ExampleSteps.step(
            new StepId("define-copy-owners"),
            new dev.erst.gridgrind.core.plan.NamedRangeSelector.WorkbookScope(
                new dev.erst.gridgrind.core.vocabulary.DefinedName("CopyOwners")),
            new dev.erst.gridgrind.core.plan.StructuredMutationAction.SetNamedRange(
                new dev.erst.gridgrind.core.vocabulary.DefinedName("CopyOwners"),
                new dev.erst.gridgrind.core.vocabulary.NamedRangeScope.Workbook(),
                dev.erst.gridgrind.core.model.formula.NamedRangeTarget.range(
                    new SheetName("Template Copy"),
                    new dev.erst.gridgrind.core.vocabulary.RangeRef("A2:A3")))),
        ExampleSteps.step(
            new StepId("insert-copy-row"),
            new dev.erst.gridgrind.core.plan.RowBandSelector.Insertion(
                new SheetName("Template Copy"), 1, 1),
            new WorkbookMutationAction.InsertRows()),
        ExampleSteps.step(
            new StepId("filter-ready"),
            ExampleSelectors.range("Template Copy", "A1:B4"),
            new dev.erst.gridgrind.core.plan.StructuredMutationAction.SetAutofilter(
                java.util.List.of(
                    dev.erst.gridgrind.core.model.table.AutofilterFilterColumnSpec.visibleButton(
                        1,
                        new dev.erst.gridgrind.core.model.table.AutofilterFilterCriterionSpec
                            .Values(java.util.List.of("Ready"), false))),
                Optional.empty())),
        ExampleSteps.read(
            new StepId("read-filter-and-row-flags"),
            ExampleSelectors.sheet("Template Copy"),
            new SheetIntrospectionQuery.GetAutofilters()),
        ExampleSteps.read(
            new StepId("step-05-read-comments"),
            new CellSelector.AllUsedInSheet(new SheetName("Template Copy")),
            new SheetIntrospectionQuery.GetComments()),
        ExampleSteps.read(
            new StepId("step-06-read-workbook-findings"),
            ExampleSelectors.workbook(),
            new InspectionAnalysisQuery.AnalyzeWorkbookFindings()));
  }

  static WorkbookPlan assertionPlan(ExamplePathLayout paths) {
    return ExampleWorkbookPlans.plan(
        new PlanId("assertion-workflow"),
        new WorkbookPlan.WorkbookSource.New(),
        new WorkbookPlan.WorkbookPersistence.None(),
        ExecutionPolicySpec.journal(new ExecutionJournalSpec(ExecutionJournalLevel.VERBOSE)),
        ExampleSteps.step(
            new StepId("ensure-budget"),
            ExampleSelectors.sheet("Budget"),
            new WorkbookMutationAction.EnsureSheet()),
        ExampleSteps.step(
            new StepId("set-title"),
            ExampleSelectors.cell("Budget", "A1"),
            new CellMutationAction.SetCell(ExampleCellValues.text("Quarterly Budget"))),
        ExampleSteps.step(
            new StepId("set-total"),
            ExampleSelectors.cell("Budget", "B2"),
            new CellMutationAction.SetCell(ExampleCellValues.number(1200.0d))),
        ExampleSteps.assertStep(
            new StepId("assert-title"),
            ExampleSelectors.cell("Budget", "A1"),
            new CellAssertion.Value(
                new dev.erst.gridgrind.core.model.value.CellValue.Text("Quarterly Budget"))),
        ExampleSteps.assertStep(
            new StepId("assert-total"),
            ExampleSelectors.cell("Budget", "B2"),
            new CellAssertion.Value(
                new dev.erst.gridgrind.core.model.value.CellValue.NumberValue(1200.0d))),
        ExampleSteps.assertStep(
            new StepId("assert-formula-health"),
            ExampleSelectors.sheet("Budget"),
            new AnalysisAssertion.AnalysisMaxSeverity(
                new InspectionAnalysisQuery.AnalyzeFormulaHealth(), AnalysisSeverity.INFO)),
        ExampleSteps.read(
            new StepId("read-budget"),
            ExampleSelectors.cells("Budget", "A1", "B2"),
            new SheetIntrospectionQuery.GetCells()));
  }

  static WorkbookPlan arrayFormulaPlan(ExamplePathLayout paths) {
    return ExampleWorkbookPlans.defaultExecutionPlan(
        new PlanId("array-formula-workflow"),
        new WorkbookPlan.WorkbookSource.New(),
        new WorkbookPlan.WorkbookPersistence.None(),
        ExampleSteps.step(
            new StepId("ensure-calc-sheet"),
            ExampleSelectors.sheet("Calc"),
            new WorkbookMutationAction.EnsureSheet()),
        ExampleSteps.step(
            new StepId("seed-source-data"),
            ExampleSelectors.range("Calc", "A1:C4"),
            new CellMutationAction.SetRange(
                ExampleCellValues.rows(
                    ExampleCellValues.row(
                        ExampleCellValues.text("Month"),
                        ExampleCellValues.text("Plan"),
                        ExampleCellValues.text("Actual")),
                    ExampleCellValues.row(
                        ExampleCellValues.text("Jan"),
                        ExampleCellValues.number(10.0d),
                        ExampleCellValues.number(12.0d)),
                    ExampleCellValues.row(
                        ExampleCellValues.text("Feb"),
                        ExampleCellValues.number(18.0d),
                        ExampleCellValues.number(16.0d)),
                    ExampleCellValues.row(
                        ExampleCellValues.text("Mar"),
                        ExampleCellValues.number(15.0d),
                        ExampleCellValues.number(21.0d))))),
        ExampleSteps.step(
            new StepId("author-array-group"),
            ExampleSelectors.range("Calc", "D2:D4"),
            new CellMutationAction.SetArrayFormula(
                new ArrayFormulaSpec(TextSourceSpec.inline("{=B2:B4*C2:C4}")))),
        ExampleSteps.read(
            new StepId("read-array-groups"),
            ExampleSelectors.sheet("Calc"),
            new SheetIntrospectionQuery.GetArrayFormulas()),
        ExampleSteps.step(
            new StepId("clear-array-group"),
            ExampleSelectors.cell("Calc", "D3"),
            new CellMutationAction.ClearArrayFormula()),
        ExampleSteps.read(
            new StepId("read-array-groups-after-clear"),
            ExampleSelectors.sheet("Calc"),
            new SheetIntrospectionQuery.GetArrayFormulas()));
  }
}
