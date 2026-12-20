package dev.erst.gridgrind.fuzz.support;

import static dev.erst.gridgrind.fuzz.support.WorkbookInvariantChecks.require;
import static dev.erst.gridgrind.fuzz.support.WorkbookInvariantChecks.requireNonBlank;

import dev.erst.gridgrind.core.model.chart.ChartReport;
import dev.erst.gridgrind.core.model.customxml.CustomXmlExportReport;
import dev.erst.gridgrind.core.model.customxml.CustomXmlMappingReport;
import dev.erst.gridgrind.core.model.drawing.CellCommentReport;
import dev.erst.gridgrind.core.model.drawing.DrawingObjectPayloadReport;
import dev.erst.gridgrind.core.model.drawing.DrawingObjectReport;
import dev.erst.gridgrind.core.model.formula.ArrayFormulaReport;
import dev.erst.gridgrind.core.model.formula.FormulaHealthReport;
import dev.erst.gridgrind.core.model.formula.FormulaSurfaceReport;
import dev.erst.gridgrind.core.model.formula.NamedRangeHealthReport;
import dev.erst.gridgrind.core.model.formula.NamedRangeReport;
import dev.erst.gridgrind.core.model.formula.NamedRangeSurfaceReport;
import dev.erst.gridgrind.core.model.layout.SheetLayoutReport;
import dev.erst.gridgrind.core.model.layout.WindowReport;
import dev.erst.gridgrind.core.model.pivot.PivotTableHealthReport;
import dev.erst.gridgrind.core.model.pivot.PivotTableReport;
import dev.erst.gridgrind.core.model.print.PrintLayoutReport;
import dev.erst.gridgrind.core.model.protection.WorkbookProtectionReport;
import dev.erst.gridgrind.core.model.security.OoxmlPackageSecurityReport;
import dev.erst.gridgrind.core.model.table.AutofilterEntryReport;
import dev.erst.gridgrind.core.model.table.AutofilterHealthReport;
import dev.erst.gridgrind.core.model.table.SheetSchemaReport;
import dev.erst.gridgrind.core.model.table.TableEntryReport;
import dev.erst.gridgrind.core.model.table.TableHealthReport;
import dev.erst.gridgrind.core.model.validation.ConditionalFormattingEntryReport;
import dev.erst.gridgrind.core.model.validation.ConditionalFormattingHealthReport;
import dev.erst.gridgrind.core.model.value.CellHyperlinkReport;
import dev.erst.gridgrind.core.model.value.HyperlinkHealthReport;
import dev.erst.gridgrind.core.plan.*;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.RequestWarning;
import dev.erst.gridgrind.core.problem.RequestWarningLocation;
import dev.erst.gridgrind.core.result.SheetSummaryReport;
import dev.erst.gridgrind.core.result.WorkbookFindingsReport;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.core.result.WorkbookResultPersistence;
import dev.erst.gridgrind.core.result.WorkbookSummary;
import dev.erst.gridgrind.core.source.*;
import dev.erst.gridgrind.engine.backend.xssf.*;
import java.nio.file.*;
import java.util.*;

/** Validates response-shape invariants over protocol-level workbook workflow outcomes. */
final class WorkbookInvariantResponseChecks {
  private WorkbookInvariantResponseChecks() {}

  static void requireResponseShape(WorkbookResult response) {
    require(response != null, "response must not be null");
    require(response.protocolVersion() != null, "protocolVersion must not be null");

    switch (response) {
      case WorkbookResult.Success success -> requireSuccessResponseShape(success);
      case WorkbookResult.Failure failure -> requireFailureResponseShape(failure);
    }
  }

  static void requireWorkflowOutcomeShape(WorkbookPlan request, WorkbookResult response) {
    Objects.requireNonNull(request, "request must not be null");
    Objects.requireNonNull(response, "response must not be null");
    requireResponseShape(response);

    WorkbookPlan.StepPartition stepPartition = request.stepPartition();
    if (response instanceof WorkbookResult.Failure failure) {
      requirePersistenceMatchesRequest(request, failure.persistence());
      require(
          failure.assertions().size() <= stepPartition.assertions().size(),
          "failure assertions size must not exceed the requested assertion count");
      for (int index = 0; index < failure.assertions().size(); index++) {
        requireAssertionMatchesRequest(
            stepPartition.assertions().get(index), failure.assertions().get(index));
      }
      return;
    }

    WorkbookResult.Success success = (WorkbookResult.Success) response;
    requirePersistenceMatchesRequest(request, success.persistence());
    require(
        success.assertions().size() == stepPartition.assertions().size(),
        "assertions size must match the requested assertion count");
    for (int index = 0; index < stepPartition.assertions().size(); index++) {
      requireAssertionMatchesRequest(
          stepPartition.assertions().get(index), success.assertions().get(index));
    }
    require(
        success.inspections().size() == stepPartition.inspections().size(),
        "inspections size must match the requested inspection count");
    for (int index = 0; index < stepPartition.inspections().size(); index++) {
      WorkbookInvariantInspectionResultChecks.requireReadMatchesRequest(
          stepPartition.inspections().get(index), success.inspections().get(index));
    }
  }

  private static void requireSuccessResponseShape(WorkbookResult.Success success) {
    require(success.persistence() != null, "persistence must not be null");
    requirePersistenceOutcomeShape(success.persistence());
    require(success.warnings() != null, "warnings must not be null");
    success.warnings().forEach(WorkbookInvariantResponseChecks::requireRequestWarningShape);
    require(success.assertions() != null, "assertions must not be null");
    success.assertions().forEach(WorkbookInvariantResponseChecks::requireAssertionResultShape);
    require(success.inspections() != null, "inspections must not be null");
    success.inspections().forEach(WorkbookInvariantResponseChecks::requireReadResultShape);
  }

  private static void requireFailureResponseShape(WorkbookResult.Failure failure) {
    require(failure.persistence() != null, "persistence must not be null");
    requirePersistenceOutcomeShape(failure.persistence());
    require(failure.assertions() != null, "assertions must not be null");
    failure.assertions().forEach(WorkbookInvariantResponseChecks::requireAssertionResultShape);
    require(failure.problem() != null, "problem must not be null");
    require(failure.problem().code() != null, "problem code must not be null");
    require(failure.problem().category() != null, "problem category must not be null");
    require(failure.problem().recovery() != null, "problem recovery must not be null");
    require(failure.problem().title() != null, "problem title must not be null");
    require(failure.problem().message() != null, "problem message must not be null");
    require(failure.problem().resolution() != null, "problem resolution must not be null");
    require(failure.problem().context() != null, "problem context must not be null");
    require(failure.problem().causes() != null, "problem causes must not be null");
    if (failure.problem().code()
        == dev.erst.gridgrind.core.problem.GridGrindProblemCode.ASSERTION_FAILED) {
      require(
          failure.assertions().stream()
              .anyMatch(result -> result instanceof AssertionResult.Failed),
          "ASSERTION_FAILED problems must carry failed assertion evidence in assertions[]");
    }
  }

  private static void requirePersistenceMatchesRequest(
      WorkbookPlan request, WorkbookResultPersistence.PersistenceOutcome persistenceOutcome) {
    WorkbookPlan.WorkbookPersistence requestPersistence = request.persistence();
    switch (requestPersistence) {
      case WorkbookPlan.WorkbookPersistence.None _ -> {
        switch (persistenceOutcome) {
          case WorkbookResultPersistence.PersistenceOutcome.NotSaved _ -> {}
          case WorkbookResultPersistence.PersistenceOutcome.SavedAs _ ->
              throw new IllegalStateException("NONE persistence must return NONE outcome");
          case WorkbookResultPersistence.PersistenceOutcome.Overwritten _ ->
              throw new IllegalStateException("NONE persistence must return NONE outcome");
        }
      }
      case WorkbookPlan.WorkbookPersistence.Overwrite _ -> {
        requirePersistenceOutcomeShape(persistenceOutcome);
        require(
            persistenceOutcome instanceof WorkbookResultPersistence.PersistenceOutcome.Overwritten,
            "OVERWRITE persistence must return OVERWRITE outcome");
        WorkbookResultPersistence.PersistenceOutcome.Overwritten overwritten =
            (WorkbookResultPersistence.PersistenceOutcome.Overwritten) persistenceOutcome;
        switch (request.source()) {
          case WorkbookPlan.WorkbookSource.ExistingFile existingFile -> {
            require(
                overwritten.sourcePath().isPresent(),
                "OVERWRITE persistence with an EXISTING source must include sourcePath");
            require(
                existingFile.path().equals(overwritten.sourcePath().orElseThrow()),
                "OVERWRITE persistence sourcePath must echo the request source path");
          }
          case WorkbookPlan.WorkbookSource.New _ ->
              require(
                  overwritten.sourcePath().isEmpty(),
                  "OVERWRITE persistence with a NEW source must omit sourcePath");
        }
      }
      case WorkbookPlan.WorkbookPersistence.SaveAs _ -> {
        requirePersistenceOutcomeShape(persistenceOutcome);
        require(
            persistenceOutcome instanceof WorkbookResultPersistence.PersistenceOutcome.SavedAs,
            "SAVE_AS persistence must return SAVE_AS outcome");
      }
    }
  }

  private static void requirePersistenceOutcomeShape(
      WorkbookResultPersistence.PersistenceOutcome persistenceOutcome) {
    switch (persistenceOutcome) {
      case WorkbookResultPersistence.PersistenceOutcome.NotSaved _ -> {}
      case WorkbookResultPersistence.PersistenceOutcome.SavedAs savedAs -> {
        requireNonBlank(savedAs.requestedPath(), "requestedPath");
        requirePublicationOutcomeShape(savedAs.publication());
      }
      case WorkbookResultPersistence.PersistenceOutcome.Overwritten overwritten -> {
        overwritten.sourcePath().ifPresent(sourcePath -> requireNonBlank(sourcePath, "sourcePath"));
        requirePublicationOutcomeShape(overwritten.publication());
      }
    }
  }

  private static void requirePublicationOutcomeShape(
      WorkbookResultPersistence.PublicationOutcome publication) {
    switch (publication) {
      case WorkbookResultPersistence.PublicationOutcome.NotAttempted _ -> {}
      case WorkbookResultPersistence.PublicationOutcome.NotPublished notPublished ->
          require(notPublished.destinationState() != null, "destination state must not be null");
      case WorkbookResultPersistence.PublicationOutcome.Published published -> {
        requireExecutionWorkbookPathShape(published.executionPath());
        require(Files.exists(Path.of(published.executionPath())), "executionPath must exist");
        require(
            published.sha256().matches("[0-9a-f]{64}"),
            "published artifact SHA-256 must be lowercase hexadecimal");
        require(published.byteSize() >= 0, "published artifact byteSize must not be negative");
        require(
            published.stagedArtifactVerification() != null,
            "staged artifact verification must not be null");
        require(published.durability() != null, "durability evidence must not be null");
      }
      case WorkbookResultPersistence.PublicationOutcome.Uncertain uncertain -> {
        requireExecutionWorkbookPathShape(uncertain.executionPath());
        require(
            uncertain.recovery()
                == WorkbookResultPersistence.PublicationOutcome.Recovery
                    .INSPECT_DESTINATION_DO_NOT_RETRY,
            "uncertain publication must prohibit blind retry");
      }
    }
  }

  private static void requireExecutionWorkbookPathShape(String executionPath) {
    require(executionPath != null, "executionPath must not be null");
    require(executionPath.endsWith(".xlsx"), "executionPath must point to .xlsx");
  }

  private static void requireRequestWarningShape(RequestWarning warning) {
    require(warning != null, "warning must not be null");
    switch (warning.location()) {
      case RequestWarningLocation.Execution _ -> {}
      case RequestWarningLocation.Step step -> {
        require(step.stepIndex() >= 0, "warning stepIndex must not be negative");
        requireNonBlank(step.stepId().value(), "warning stepId");
        requireNonBlank(step.stepType(), "warning stepType");
      }
      case RequestWarningLocation.RequestPath requestPath -> {
        requireNonBlank(requestPath.path(), "warning request path");
        requireNonBlank(requestPath.pathRole(), "warning request path role");
      }
      case RequestWarningLocation.RequestByteOffset requestByteOffset ->
          require(requestByteOffset.byteOffset() >= 0, "warning byteOffset must not be negative");
      case RequestWarningLocation.FormulaCell formulaCell -> {
        requireNonBlank(formulaCell.sheetName().value(), "warning formula sheetName");
        requireNonBlank(formulaCell.address(), "warning formula address");
        requireNonBlank(formulaCell.formula(), "warning formula");
      }
    }
    requireNonBlank(warning.message(), "warning message");
  }

  private static void requireAssertionMatchesRequest(
      dev.erst.gridgrind.core.plan.AssertionStep assertionStep, AssertionResult assertionResult) {
    require(
        assertionStep.stepId().equals(assertionResult.stepId()),
        "assertion result stepId must match the request");
    require(
        SequenceIntrospection.assertionKind(assertionStep).equals(assertionResult.assertionType()),
        "assertion result type must match the requested assertion kind");
  }

  private static void requireAssertionResultShape(AssertionResult assertionResult) {
    require(assertionResult != null, "assertion result must not be null");
    requireNonBlank(assertionResult.stepId().value(), "assertion stepId");
    requireNonBlank(assertionResult.assertionType(), "assertionType");
    switch (assertionResult) {
      case AssertionResult.NotRun _ ->
          throw new AssertionError(
              "Observed assertion list must only contain executed assertions.");
      case AssertionResult.Passed passed ->
          require(
              passed.status() == dev.erst.gridgrind.core.plan.AssertionStatus.PASSED,
              "passed assertion result must report PASSED");
      case AssertionResult.Failed failed -> {
        require(
            failed.status() == dev.erst.gridgrind.core.plan.AssertionStatus.FAILED,
            "failed assertion result must report FAILED");
        requireAssertionFailureShape(failed.failure());
        require(
            failed.stepId().equals(failed.failure().stepId()),
            "failed assertion result stepId must match failure evidence");
        require(
            failed.assertionType().equals(failed.failure().assertionType()),
            "failed assertion result type must match failure evidence");
      }
    }
  }

  private static void requireAssertionFailureShape(AssertionFailure assertionFailure) {
    require(assertionFailure != null, "assertionFailure must not be null");
    requireNonBlank(assertionFailure.stepId().value(), "assertionFailure stepId");
    requireNonBlank(assertionFailure.assertionType(), "assertionFailure assertionType");
    require(assertionFailure.target() != null, "assertionFailure target must not be null");
    require(assertionFailure.assertion() != null, "assertionFailure assertion must not be null");
    require(
        assertionFailure.observations() != null, "assertionFailure observations must not be null");
    assertionFailure
        .observations()
        .forEach(WorkbookInvariantResponseChecks::requireReadResultShape);
  }

  private static void requireReadResultShape(InspectionResult readResult) {
    require(readResult.stepId() != null, "read stepId must not be null");
    require(!readResult.stepId().value().isBlank(), "read stepId must not be blank");

    switch (readResult) {
      case WorkbookInspectionResult.WorkbookSummaryResult result ->
          requireWorkbookSummaryShape(result.workbook());
      case WorkbookInspectionResult.PackageSecurityResult result ->
          requirePackageSecurityShape(result.security());
      case WorkbookInspectionResult.WorkbookProtectionResult result ->
          requireWorkbookProtectionShape(result.protection());
      case WorkbookInspectionResult.CustomXmlMappingsResult result ->
          result.mappings().forEach(WorkbookInvariantResponseChecks::requireCustomXmlMappingShape);
      case WorkbookInspectionResult.CustomXmlExportResult result ->
          requireCustomXmlExportShape(result.export());
      case WorkbookInspectionResult.NamedRangesResult result ->
          result.namedRanges().forEach(WorkbookInvariantResponseChecks::requireNamedRangeShape);
      case WorkbookInspectionResult.SheetsResult result ->
          result
              .sheetNames()
              .forEach(name ->
                  require(
                      name != null && !name.value().isBlank(),
                      "sheets sheetName must not be blank"));
      case SheetInspectionResult.SheetSummaryResult result ->
          requireSheetSummaryShape(result.sheet());
      case SheetInspectionResult.ArrayFormulasResult result ->
          result.arrayFormulas().forEach(WorkbookInvariantResponseChecks::requireArrayFormulaShape);
      case SheetInspectionResult.CellsResult result -> {
        require(result.sheetName() != null, "cells sheetName must not be null");
        require(!result.sheetName().value().isBlank(), "cells sheetName must not be blank");
        result.cells().forEach(WorkbookInvariantResponseChecks::requireCellReportShape);
      }
      case SheetInspectionResult.WindowResult result -> requireWindowShape(result.window());
      case SheetInspectionResult.MergedRegionsResult result -> {
        require(result.sheetName() != null, "merged regions sheetName must not be null");
        require(
            !result.sheetName().value().isBlank(), "merged regions sheetName must not be blank");
        result
            .mergedRegions()
            .forEach(region ->
                require(
                    !region.range().value().isBlank(), "merged region range must not be blank"));
      }
      case SheetInspectionResult.HyperlinksResult result -> {
        require(result.sheetName() != null, "hyperlinks sheetName must not be null");
        require(!result.sheetName().value().isBlank(), "hyperlinks sheetName must not be blank");
        result.hyperlinks().forEach(WorkbookInvariantResponseChecks::requireHyperlinkEntryShape);
      }
      case SheetInspectionResult.CommentsResult result -> {
        require(result.sheetName() != null, "comments sheetName must not be null");
        require(!result.sheetName().value().isBlank(), "comments sheetName must not be blank");
        result.comments().forEach(WorkbookInvariantResponseChecks::requireCommentEntryShape);
      }
      case WorkbookAssetInspectionResult.DrawingObjectsResult result -> {
        require(result.sheetName() != null, "drawing objects sheetName must not be null");
        require(
            !result.sheetName().value().isBlank(), "drawing objects sheetName must not be blank");
        result.drawingObjects().forEach(WorkbookInvariantResponseChecks::requireDrawingObjectShape);
      }
      case WorkbookAssetInspectionResult.ChartsResult result -> {
        require(result.sheetName() != null, "charts sheetName must not be null");
        require(!result.sheetName().value().isBlank(), "charts sheetName must not be blank");
        result.charts().forEach(WorkbookInvariantResponseChecks::requireChartReportShape);
      }
      case WorkbookAssetInspectionResult.PivotTablesResult result ->
          result.pivotTables().forEach(WorkbookInvariantResponseChecks::requirePivotTableShape);
      case WorkbookAssetInspectionResult.DrawingObjectPayloadResult result -> {
        require(result.sheetName() != null, "drawing payload sheetName must not be null");
        require(
            !result.sheetName().value().isBlank(), "drawing payload sheetName must not be blank");
        requireDrawingObjectPayloadShape(result.payload());
      }
      case SheetInspectionResult.SheetLayoutResult result ->
          requireSheetLayoutShape(result.layout());
      case SheetInspectionResult.PrintLayoutResult result ->
          requirePrintLayoutShape(result.layout());
      case SheetInspectionResult.DataValidationsResult result -> {
        require(result.sheetName() != null, "data validations sheetName must not be null");
        require(
            !result.sheetName().value().isBlank(), "data validations sheetName must not be blank");
        result
            .validations()
            .forEach(WorkbookInvariantResponseChecks::requireDataValidationEntryShape);
      }
      case SheetInspectionResult.ConditionalFormattingResult result -> {
        require(result.sheetName() != null, "conditional formatting sheetName must not be null");
        require(
            !result.sheetName().value().isBlank(),
            "conditional formatting sheetName must not be blank");
        result
            .conditionalFormattingBlocks()
            .forEach(WorkbookInvariantResponseChecks::requireConditionalFormattingEntryShape);
      }
      case SheetInspectionResult.AutofiltersResult result -> {
        require(result.sheetName() != null, "autofilters sheetName must not be null");
        require(!result.sheetName().value().isBlank(), "autofilters sheetName must not be blank");
        result.autofilters().forEach(WorkbookInvariantResponseChecks::requireAutofilterEntryShape);
      }
      case WorkbookAssetInspectionResult.TablesResult result ->
          result.tables().forEach(WorkbookInvariantResponseChecks::requireTableEntryShape);
      case WorkbookSurfaceInspectionResult.FormulaSurfaceResult result ->
          requireFormulaSurfaceShape(result.surface());
      case WorkbookSurfaceInspectionResult.SheetSchemaResult result ->
          requireSheetSchemaShape(result.surface());
      case WorkbookSurfaceInspectionResult.NamedRangeSurfaceResult result ->
          requireNamedRangeSurfaceShape(result.surface());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.FormulaHealthResult result ->
          requireFormulaHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.DataValidationHealthResult result ->
          requireDataValidationHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.ConditionalFormattingHealthResult
              result ->
          requireConditionalFormattingHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.AutofilterHealthResult result ->
          requireAutofilterHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.TableHealthResult result ->
          requireTableHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.PivotTableHealthResult result ->
          requirePivotTableHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.HyperlinkHealthResult result ->
          requireHyperlinkHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.NamedRangeHealthResult result ->
          requireNamedRangeHealthShape(result.analysis());
      case dev.erst.gridgrind.core.plan.WorkbookAnalysisResult.WorkbookFindingsResult result ->
          requireWorkbookFindingsShape(result.analysis());
    }
  }

  static void requireWorkbookSummaryShape(WorkbookSummary workbook) {
    WorkbookInvariantWorkbookSurfaceChecks.requireWorkbookSummaryShape(workbook);
  }

  static void requireSheetSummaryShape(SheetSummaryReport sheet) {
    WorkbookInvariantWorkbookSurfaceChecks.requireSheetSummaryShape(sheet);
  }

  static void requireDrawingObjectShape(DrawingObjectReport drawingObject) {
    WorkbookInvariantWorkbookSurfaceChecks.requireDrawingObjectShape(drawingObject);
  }

  static void requireDrawingObjectPayloadShape(DrawingObjectPayloadReport payload) {
    WorkbookInvariantWorkbookSurfaceChecks.requireDrawingObjectPayloadShape(payload);
  }

  static void requireChartReportShape(ChartReport chart) {
    WorkbookInvariantWorkbookSurfaceChecks.requireChartReportShape(chart);
  }

  private static void requireWindowShape(WindowReport window) {
    WorkbookInvariantAnalysisSurfaceChecks.requireWindowShape(window);
  }

  private static void requireHyperlinkEntryShape(CellHyperlinkReport hyperlink) {
    WorkbookInvariantAnalysisSurfaceChecks.requireHyperlinkEntryShape(hyperlink);
  }

  private static void requireCommentEntryShape(CellCommentReport comment) {
    WorkbookInvariantAnalysisSurfaceChecks.requireCommentEntryShape(comment);
  }

  private static void requireSheetLayoutShape(SheetLayoutReport layout) {
    WorkbookInvariantAnalysisSurfaceChecks.requireSheetLayoutShape(layout);
  }

  private static void requirePrintLayoutShape(PrintLayoutReport layout) {
    WorkbookInvariantAnalysisSurfaceChecks.requirePrintLayoutShape(layout);
  }

  private static void requireDataValidationEntryShape(
      dev.erst.gridgrind.core.model.validation.DataValidationEntryReport validation) {
    WorkbookInvariantAnalysisSurfaceChecks.requireDataValidationEntryShape(validation);
  }

  private static void requireAutofilterEntryShape(AutofilterEntryReport autofilter) {
    WorkbookInvariantAnalysisSurfaceChecks.requireAutofilterEntryShape(autofilter);
  }

  private static void requireConditionalFormattingEntryShape(
      ConditionalFormattingEntryReport conditionalFormatting) {
    WorkbookInvariantAnalysisSurfaceChecks.requireConditionalFormattingEntryShape(
        conditionalFormatting);
  }

  static void requireTableEntryShape(TableEntryReport table) {
    WorkbookInvariantAnalysisSurfaceChecks.requireTableEntryShape(table);
  }

  static void requirePivotTableShape(PivotTableReport pivotTable) {
    WorkbookInvariantAnalysisSurfaceChecks.requirePivotTableShape(pivotTable);
  }

  private static void requireFormulaSurfaceShape(FormulaSurfaceReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireFormulaSurfaceShape(analysis);
  }

  private static void requireSheetSchemaShape(SheetSchemaReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireSheetSchemaShape(analysis);
  }

  private static void requireNamedRangeSurfaceShape(NamedRangeSurfaceReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireNamedRangeSurfaceShape(analysis);
  }

  static void requireFormulaHealthShape(FormulaHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireFormulaHealthShape(analysis);
  }

  static void requireDataValidationHealthShape(
      dev.erst.gridgrind.core.model.validation.DataValidationHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireDataValidationHealthShape(analysis);
  }

  static void requireConditionalFormattingHealthShape(ConditionalFormattingHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireConditionalFormattingHealthShape(analysis);
  }

  static void requireAutofilterHealthShape(AutofilterHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireAutofilterHealthShape(analysis);
  }

  static void requireTableHealthShape(TableHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireTableHealthShape(analysis);
  }

  static void requirePivotTableHealthShape(PivotTableHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requirePivotTableHealthShape(analysis);
  }

  static void requireHyperlinkHealthShape(HyperlinkHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireHyperlinkHealthShape(analysis);
  }

  static void requireNamedRangeHealthShape(NamedRangeHealthReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireNamedRangeHealthShape(analysis);
  }

  static void requireWorkbookFindingsShape(WorkbookFindingsReport analysis) {
    WorkbookInvariantAnalysisSurfaceChecks.requireWorkbookFindingsShape(analysis);
  }

  private static void requireCellReportShape(
      dev.erst.gridgrind.core.model.value.CellReport cellReport) {
    WorkbookInvariantCellSurfaceChecks.requireCellReportShape(cellReport);
  }

  static void requireNamedRangeShape(NamedRangeReport namedRange) {
    WorkbookInvariantCellSurfaceChecks.requireNamedRangeShape(namedRange);
  }

  static void requireWorkbookProtectionShape(WorkbookProtectionReport protection) {
    WorkbookInvariantCellSurfaceChecks.requireWorkbookProtectionShape(protection);
  }

  static void requirePackageSecurityShape(OoxmlPackageSecurityReport security) {
    WorkbookInvariantCellSurfaceChecks.requirePackageSecurityShape(security);
  }

  static void requireCustomXmlMappingShape(CustomXmlMappingReport mapping) {
    WorkbookInvariantCellSurfaceChecks.requireCustomXmlMappingShape(mapping);
  }

  static void requireCustomXmlExportShape(CustomXmlExportReport export) {
    WorkbookInvariantCellSurfaceChecks.requireCustomXmlExportShape(export);
  }

  static void requireArrayFormulaShape(ArrayFormulaReport arrayFormula) {
    WorkbookInvariantCellSurfaceChecks.requireArrayFormulaShape(arrayFormula);
  }
}
