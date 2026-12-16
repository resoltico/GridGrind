package dev.erst.gridgrind.engine.runtime;

import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.*;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.plan.*;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.RequestWarning;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.RangeRef;
import dev.erst.gridgrind.core.vocabulary.SheetCopyPosition;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.util.List;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

/** Tests request warnings derived from same-request spaced sheet-name formula references. */
class GridGrindRequestWarningsTest {
  @ParameterizedTest
  @CsvSource(
      delimiter = '|',
      value = {
        "Budget | A1 | SUM(BUDGET!$A$1) | true",
        "Budget Review | A1 | SUM('Budget Review'!A$1) | true",
        "O'Brien | A1 | SUM('O''Brien'!$A1) | true",
        "Budget | A1 | SUM(Other!A1) | false",
        "Budget | A1 | SUM('A1 Sheet'!B2) | false",
        "Budget | A1 | SUM(T[[#Data],[A1]]) | false",
        "Budget | A1 | SUM(A1,Table1[Amount]) | false",
        "Budget | A1 | SUM(Table1[Amount]) | false",
        "Budget | A1 | SUM(A1,B2) | true",
        "Budget | A1 | SUM([Other.xlsx]Budget!A1) | false",
        "Budget | A1 | SUM(Other:Budget!A1) | false",
        "Budget | A1 | A1!B2 | false",
        "Budget | LOG10 | LOG10(2) | false",
        "Budget | A2 | SUM(A:A) | true",
        "Budget | B2 | SUM(2:2) | true",
        "Budget | B2 | SUM(Z9:A1) | true",
        "Budget | B2 | SUM(Budget!A1:C3) | true",
        "Budget Review | B2 | SUM('Budget Review'!A:A) | false",
        "Budget Review | B2 | SUM('Budget Review'!2:2) | true",
        "Budget | A1 | OFFSET(A2,-1,0) | false",
        "Budget | A1 | SUM(A1,Rate) | true",
        "Budget | A1 | SUM(A1,Budget!Rate) | true",
        "Budget | A1 | SUM(A1,UnknownRate) | true",
        "Budget | A1 | Rate*2 | false",
        "Budget | A1 | Budget!Rate*2 | false",
        "Budget | A1 | CustomRate(A1) | true",
        "Budget | A1 | SUM(A1,Rate | false",
        "Budget | A1 | A1+ | false"
      })
  void distinguishesDirectReferencesFromFormulaNames(
      String sheet, String address, String formula, boolean warns) {
    WorkbookPlan plan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new CellSelector.ByAddress(new SheetName(sheet), new CellAddress(address)),
                    new CellMutationAction.SetCell(formulaCell(formula)))));
    assertEquals(
        warns,
        GridGrindRequestWarnings.collect(plan).stream()
            .anyMatch(warning ->
                warning.code()
                    == dev.erst.gridgrind.core.problem.GridGrindWarningCode.DIRECT_SELF_REFERENCE));
  }

  @Test
  void parsesAQualifiedReferenceToASheetIntroducedByALaterStep() {
    WorkbookPlan plan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Now")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Now"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(formulaCell("'Later'!A1+A1"))),
                mutate(
                    new SheetSelector.ByName(new SheetName("Later")),
                    new WorkbookMutationAction.EnsureSheet())));
    List<RequestWarning> warnings = GridGrindRequestWarnings.collect(plan);
    assertEquals(1, warnings.size());
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindWarningCode.DIRECT_SELF_REFERENCE,
        warnings.getFirst().code());
  }

  @Test
  void warnsForDirectSelfReferenceButNotOtherSheetOrQuotedText() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(formulaCell("SUM($A$1)"))),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A2")),
                    new CellMutationAction.SetCell(formulaCell("Other!A2"))),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A3")),
                    new CellMutationAction.SetCell(formulaCell("INDIRECT(\"A3\")")))));
    List<RequestWarning> warnings = GridGrindRequestWarnings.collect(request);
    assertEquals(1, warnings.size());
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindWarningCode.DIRECT_SELF_REFERENCE,
        warnings.getFirst().code());
  }

  @Test
  void warnsWhenSetCellFormulaReferencesSameRequestSpacedSheetWithoutQuotes() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget Review")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(formulaCell("SUM(Budget Review!A1)")))));

    List<RequestWarning> warnings = GridGrindRequestWarnings.collect(request);

    assertEquals(1, warnings.size());
    dev.erst.gridgrind.core.problem.RequestWarningLocation.Step location =
        assertInstanceOf(
            dev.erst.gridgrind.core.problem.RequestWarningLocation.Step.class,
            warnings.getFirst().location());
    assertEquals(2, location.stepIndex());
    assertEquals("step-03-set-cell", location.stepId().value());
    assertEquals("SET_CELL", location.stepType());
    assertTrue(warnings.getFirst().message().contains("Budget Review"));
    assertTrue(warnings.getFirst().message().contains("'Sheet Name'!A1"));
  }

  @Test
  void ignoresAnIncompatibleButStructurallyBoundEnsureSheetTarget() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(new WorkbookSelector.Current(), new WorkbookMutationAction.EnsureSheet())));

    assertEquals(List.of(), GridGrindRequestWarnings.collect(request));
  }

  @Test
  void doesNotWarnWhenSpacedSheetReferencesAreQuotedOrOnlyAppearInsideStrings() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget Review")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(formulaCell("SUM('Budget Review'!A1)"))),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A2")),
                    new CellMutationAction.SetCell(
                        formulaCell("INDIRECT(\"Budget Review!A1\")")))));

    assertEquals(List.of(), GridGrindRequestWarnings.collect(request));
  }

  @Test
  void doesNotWarnWhenAnotherSheetNameOnlyContainsTheSpacedNameAsASuffix() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget Review")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(formulaCell("SUM(Annual Budget Review!A1)")))));

    assertEquals(List.of(), GridGrindRequestWarnings.collect(request));
  }

  @Test
  void warnsWhenRenameAndCopyOperationsIntroduceSpacedSheetNames() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget")),
                    new WorkbookMutationAction.RenameSheet(new SheetName("Budget Review"))),
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget Review")),
                    new WorkbookMutationAction.CopySheet(
                        new SheetName("Annual Budget Review"),
                        new SheetCopyPosition.AppendAtEnd())),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Formula(
                            dev.erst.gridgrind.core.source.TextSourceSpec.inline(
                                "SUM(Budget Review!A1,Annual Budget Review!$A$1)"))))));

    assertEquals(
        List.of(
            new RequestWarning(
                dev.erst.gridgrind.core.problem.GridGrindWarningCode.UNQUOTED_SHEET_NAME_IN_FORMULA,
                4,
                new StepId("step-05-set-cell"),
                "SET_CELL",
                "Formula references same-request sheet names with spaces without single quotes: Budget Review, Annual Budget Review. Use 'Sheet Name'!A1 syntax.")),
        GridGrindRequestWarnings.collect(request));
  }

  @Test
  void doesNotWarnWhenUnquotedSheetTokensDoNotStartACellReference() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget Review")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(formulaCell("Budget Review!"))),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A2")),
                    new CellMutationAction.SetCell(formulaCell("T(Budget Review!1)"))),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A3")),
                    new CellMutationAction.SetCell(
                        formulaCell("T(\"Budget Review!A1\"\" suffix\")"))),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A4")),
                    new CellMutationAction.SetCell(formulaCell("\"Budget Review!A1\"")))));

    assertEquals(List.of(), GridGrindRequestWarnings.collect(request));
  }

  @Test
  void collectsWarningsFromSetRangeAndAppendRowFormulaCells() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget Review")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new RangeSelector.ByRange(new SheetName("Summary"), new RangeRef("A1:B1")),
                    new CellMutationAction.SetRange(
                        new dev.erst.gridgrind.core.model.value.CellGridSpec.Typed(
                            List.of(List.of(formulaCell("Budget Review!A1"), textCell("ok")))))),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new CellMutationAction.AppendRow(
                        new dev.erst.gridgrind.core.model.value.CellRowSpec.Typed(
                            List.of(textCell("Total"), formulaCell("SUM(Budget Review!A1)")))))));

    List<RequestWarning> warnings = GridGrindRequestWarnings.collect(request);

    assertEquals(
        List.of(
            new RequestWarning(
                dev.erst.gridgrind.core.problem.GridGrindWarningCode.UNQUOTED_SHEET_NAME_IN_FORMULA,
                2,
                new StepId("step-03-set-range"),
                "SET_RANGE",
                "Formula references same-request sheet names with spaces without single quotes: Budget Review. Use 'Sheet Name'!A1 syntax."),
            new RequestWarning(
                dev.erst.gridgrind.core.problem.GridGrindWarningCode.UNQUOTED_SHEET_NAME_IN_FORMULA,
                3,
                new StepId("step-04-append-row"),
                "APPEND_ROW",
                "Formula references same-request sheet names with spaces without single quotes: Budget Review. Use 'Sheet Name'!A1 syntax.")),
        warnings);
  }

  @Test
  void doesNotWarnWhenFormulaSourceIsNotInline() {
    WorkbookPlan request =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            List.of(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget Review")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new SheetSelector.ByName(new SheetName("Summary")),
                    new WorkbookMutationAction.EnsureSheet()),
                mutate(
                    new CellSelector.ByAddress(new SheetName("Summary"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Formula(
                            dev.erst.gridgrind.core.source.TextSourceSpec.utf8File(
                                "formula.txt"))))));

    assertEquals(List.of(), GridGrindRequestWarnings.collect(request));
  }
}
