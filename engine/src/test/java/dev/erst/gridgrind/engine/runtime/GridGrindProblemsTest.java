package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.*;

import dev.erst.gridgrind.core.plan.*;
import dev.erst.gridgrind.core.plan.AssertionFailure;
import dev.erst.gridgrind.core.plan.CellSelector;
import dev.erst.gridgrind.core.problem.ActionableInvariantMessage;
import dev.erst.gridgrind.core.problem.GridGrindProblemCategory;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.GridGrindProblemDetail;
import dev.erst.gridgrind.core.problem.InvalidJsonException;
import dev.erst.gridgrind.core.problem.InvalidRequestException;
import dev.erst.gridgrind.core.problem.InvalidRequestShapeException;
import dev.erst.gridgrind.core.problem.MessageInvariant;
import dev.erst.gridgrind.core.problem.MessageShape;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces;
import dev.erst.gridgrind.core.problem.ProblemContextWorkbookSurfaces;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.SheetLabel;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import dev.erst.gridgrind.engine.backend.xssf.InvalidSigningConfigurationException;
import dev.erst.gridgrind.engine.backend.xssf.InvalidWorkbookPasswordException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookPasswordRequiredException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookSecurityException;
import dev.erst.gridgrind.engine.formulas.ArrayFormulaStructureException;
import dev.erst.gridgrind.engine.formulas.InvalidFormulaException;
import java.io.IOException;
import java.nio.file.FileAlreadyExistsException;
import java.time.DateTimeException;
import java.util.List;
import java.util.Optional;
import org.junit.jupiter.api.Test;

/** Tests for GridGrindProblems exception classification and context enrichment. */
class GridGrindProblemsTest {
  @Test
  void classifiesProblemCodesAcrossProtocolAndTransportFamilies() {
    assertEquals(
        GridGrindProblemCode.INVALID_JSON,
        GridGrindProblems.codeFor(
            new InvalidJsonException(
                "bad json",
                Optional.of("steps[0]"),
                Optional.of(4),
                Optional.of(12),
                new IllegalArgumentException("bad"))));
    assertEquals(
        GridGrindProblemCode.INVALID_REQUEST_SHAPE,
        GridGrindProblems.codeFor(
            badShape(Optional.of("steps[0]"), Optional.of(4), Optional.of(12))));
    assertEquals(
        GridGrindProblemCode.INVALID_REQUEST,
        GridGrindProblems.codeFor(
            badRequest(Optional.of("steps[0].target.rowCount"), Optional.of(6), Optional.of(41))));
    assertEquals(GridGrindProblemCode.IO_ERROR, GridGrindProblems.codeFor(new IOException("disk")));
    assertEquals(
        GridGrindProblemCode.INVALID_REQUEST,
        GridGrindProblems.codeFor(new IllegalArgumentException("bad")));
    assertEquals(
        GridGrindProblemCode.WORKBOOK_PASSWORD_REQUIRED,
        GridGrindProblems.codeFor(new WorkbookPasswordRequiredException()));
    assertEquals(
        GridGrindProblemCode.INVALID_WORKBOOK_PASSWORD,
        GridGrindProblems.codeFor(new InvalidWorkbookPasswordException()));
    assertEquals(
        GridGrindProblemCode.INVALID_SIGNING_CONFIGURATION,
        GridGrindProblems.codeFor(new InvalidSigningConfigurationException("bad signing")));
    assertEquals(
        GridGrindProblemCode.WORKBOOK_SECURITY_ERROR,
        GridGrindProblems.codeFor(new WorkbookSecurityException("crypto failed", null)));
    assertEquals(
        GridGrindProblemCode.INVALID_REQUEST,
        GridGrindProblems.codeFor(new DateTimeException("bad date")));
    AssertionFailure assertionFailure =
        new AssertionFailure(
            new StepId("assert-total"),
            "EXPECT_CELL_VALUE",
            new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("B4")),
            new CellAssertion.Value(
                new dev.erst.gridgrind.core.model.value.CellValue.NumberValue(42.0d)),
            List.of());
    assertEquals(
        GridGrindProblemCode.ASSERTION_FAILED,
        GridGrindProblems.codeFor(
            new AssertionFailedException("assertion failed", assertionFailure)));
    assertEquals(
        GridGrindProblemCode.INTERNAL_ERROR,
        GridGrindProblems.codeFor(new UnsupportedOperationException("boom")));
  }

  @Test
  void buildsStructuredProblemsAndPublicDiagnostics() {
    ProblemContext context =
        new ProblemContext.ValidateRequest(
            ProblemContextRequestSurfaces.RequestShape.known("NEW", "NONE"));
    InvalidRequestException exception =
        new InvalidRequestException(
            new MessageInvariant("bad request", Optional.of("steps[0].target.rowCount")),
            Optional.of("steps[0].target.rowCount"),
            Optional.of(6),
            Optional.of(41),
            new IllegalArgumentException("root cause"));
    GridGrindProblemDetail.Problem problem = GridGrindProblems.fromException(exception, context);

    assertEquals(GridGrindProblemCode.INVALID_REQUEST, problem.code());
    assertEquals(GridGrindProblemCategory.REQUEST, problem.category());
    assertEquals(1, problem.causes().size());
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, problem.causes().getFirst().code());
    assertEquals("VALIDATE_REQUEST", problem.causes().getFirst().stage());
    assertSame(context, problem.context());
  }

  @Test
  void arrayStructureFailureKeepsTheMasterSeparateFromTheRequestedFormula() {
    var request = ProblemContextRequestSurfaces.RequestShape.known("EXISTING", "NONE");
    var step =
        new ProblemContextWorkbookSurfaces.StepReference(
            1, new StepId("observe"), "INSPECTION", "GET_CELLS");
    var requested =
        ProblemContextWorkbookSurfaces.ProblemLocation.formulaCell(
            new SheetLabel("Dependent"), "E1", "Calc!D3+1");
    var context = new ProblemContext.ExecuteStep(request, step, requested);
    var failure =
        new ArrayFormulaStructureException(
            "Calc", "D2", "B2:B4*C2:C4", "Array Calc!D2:D4 is missing its D3 record.", true);

    var problem = GridGrindProblems.fromException(failure, context);
    assertEquals(GridGrindProblemCode.UNSUPPORTED_FORMULA, problem.code());
    var reported = assertInstanceOf(ProblemContext.ExecuteStep.class, problem.context());
    assertEquals(step, reported.step());
    assertEquals(
        ProblemContextWorkbookSurfaces.ProblemLocation.formulaCell(
            new SheetLabel("Calc"), "D2", "B2:B4*C2:C4"),
        reported.location());
    assertTrue(problem.resolution().contains("CLEAR_ARRAY_FORMULA"));
  }

  @Test
  void internalFailuresExposeOnlyTypeAndGridGrindFrame() {
    var secret = new IllegalStateException("private workbook content");
    secret.setStackTrace(
        new StackTraceElement[] {
          new StackTraceElement(
              "dev.erst.gridgrind.engine.runtime.Executor", "run", "Executor.java", 12),
          new StackTraceElement(
              "dev.erst.gridgrind.engine.runtime.Host", "execute", "Host.java", 15),
          new StackTraceElement("java.lang.Thread", "run", "Thread.java", 1)
        });
    var problem =
        GridGrindProblems.fromException(
            secret,
            new ProblemContext.ExecuteRequest(
                ProblemContextRequestSurfaces.RequestShape.unknown()));
    var cause = problem.causes().getFirst();
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, problem.code());
    assertEquals(Optional.of(IllegalStateException.class.getName()), cause.exceptionType());
    assertEquals(Optional.of("dev.erst.gridgrind.engine.runtime.Executor#run"), cause.frame());
    assertEquals(cause.exceptionType(), GridGrindProblems.problemCause(problem).exceptionType());
    assertEquals(cause.frame(), GridGrindProblems.problemCause(problem).frame());
    assertFalse(cause.message().contains("private workbook content"));

    var nativeCause = new IllegalStateException("private native detail");
    nativeCause.setStackTrace(
        new StackTraceElement[] {
          new StackTraceElement("org.apache.poi.Native", "read", "Native.java", 2)
        });
    var wrapper = new UnsupportedOperationException("private wrapper detail", nativeCause);
    wrapper.setStackTrace(
        new StackTraceElement[] {
          new StackTraceElement(
              "dev.erst.gridgrind.engine.runtime.Loader", "open", "Loader.java", 7)
        });
    var wrapped =
        GridGrindProblems.fromException(
            wrapper,
            new ProblemContext.ExecuteRequest(
                ProblemContextRequestSurfaces.RequestShape.unknown()));
    assertEquals(
        Optional.of("dev.erst.gridgrind.engine.runtime.Loader#open"),
        wrapped.causes().getFirst().frame());
  }

  @Test
  void explicitInternalErrorsRedactExceptionsThatUsuallyMeanInvalidRequest() {
    var secret =
        new InvalidRequestException(
            new ActionableInvariantMessage(
                "private workbook content", "private repair detail", Optional.empty()),
            Optional.empty(),
            Optional.empty(),
            Optional.empty(),
            null);
    secret.setStackTrace(
        new StackTraceElement[] {
          new StackTraceElement(
              "dev.erst.gridgrind.engine.runtime.Executor", "close", "Executor.java", 12)
        });
    var problem =
        GridGrindProblems.problem(
            GridGrindProblemCode.INTERNAL_ERROR,
            "unexpected cleanup failure",
            new ProblemContext.ExecuteRequest(ProblemContextRequestSurfaces.RequestShape.unknown()),
            secret);
    var cause = problem.causes().getFirst();
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, cause.code());
    assertEquals(Optional.of(InvalidRequestException.class.getName()), cause.exceptionType());
    assertEquals(Optional.of("dev.erst.gridgrind.engine.runtime.Executor#close"), cause.frame());
    assertFalse(cause.message().contains("private workbook content"));
    assertFalse(problem.resolution().contains("private repair detail"));
  }

  @Test
  void supportsExplicitProblemsAndSupplementalDiagnostics() {
    ProblemContext context =
        new ProblemContext.WriteResponse(
            ProblemContextRequestSurfaces.ResponseOutput.responseFile("/tmp/response.json"));

    GridGrindProblemDetail.Problem explicit =
        GridGrindProblems.problem(
            GridGrindProblemCode.IO_ERROR, "disk failed", context, new IOException("disk failed"));
    assertEquals(GridGrindProblemCode.IO_ERROR, explicit.code());
    assertEquals(1, explicit.causes().size());

    GridGrindProblemDetail.ProblemCause supplemental =
        GridGrindProblems.supplementalCause(
            "EXECUTE_REQUEST",
            new IOException("close failed"),
            "Workbook close failed after the primary problem");
    assertEquals("EXECUTE_REQUEST", supplemental.stage());

    GridGrindProblemDetail.Problem augmented =
        GridGrindProblems.appendCause(explicit, supplemental);
    assertEquals(2, augmented.causes().size());
    assertEquals(GridGrindProblemCode.IO_ERROR, GridGrindProblems.problemCause(explicit).code());

    GridGrindProblemDetail.ProblemCause withoutPrefix =
        GridGrindProblems.supplementalCause("EXECUTE_REQUEST", new IOException("disk failed"), "");
    assertEquals("disk failed", withoutPrefix.message());
    assertEquals(GridGrindProblemCode.IO_ERROR, withoutPrefix.code());
    assertEquals(
        "disk failed",
        GridGrindProblems.supplementalCause("EXECUTE_REQUEST", new IOException("disk failed"), null)
            .message());

    GridGrindProblemDetail.Problem withoutCauses =
        GridGrindProblems.problem(
            GridGrindProblemCode.INVALID_REQUEST,
            "bad request",
            new ProblemContext.ValidateRequest(
                ProblemContextRequestSurfaces.RequestShape.known("NEW", "NONE")),
            List.of());
    assertEquals(List.of(), withoutCauses.causes());

    GridGrindProblemDetail.Problem assertionProblem =
        GridGrindProblems.fromException(
            new AssertionFailedException(
                "assertion failed",
                new AssertionFailure(
                    new StepId("assert-total"),
                    "EXPECT_CELL_VALUE",
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("B4")),
                    new CellAssertion.Value(
                        new dev.erst.gridgrind.core.model.value.CellValue.NumberValue(42.0d)),
                    List.of())),
            new ProblemContext.ExecuteStep(
                ProblemContextRequestSurfaces.RequestShape.known("NEW", "NONE"),
                new ProblemContextWorkbookSurfaces.StepReference(
                    1, new StepId("assert-total"), "ASSERTION", "EXPECT_CELL_VALUE"),
                ProblemContextWorkbookSurfaces.ProblemLocation.cell(
                    new SheetLabel("Budget"), "B4")));
    assertEquals(GridGrindProblemCategory.ASSERTION, assertionProblem.category());
    assertEquals(GridGrindProblemCode.ASSERTION_FAILED, assertionProblem.code());
  }

  @Test
  void enrichesPayloadContextFromPayloadExceptions() {
    ProblemContext.ReadRequest readContext =
        new ProblemContext.ReadRequest(
            ProblemContextRequestSurfaces.RequestInput.requestFile("/tmp/request.json"),
            ProblemContextRequestSurfaces.JsonLocation.unavailable());

    GridGrindProblemDetail.Problem problem =
        GridGrindProblems.fromException(
            badRequest(Optional.of("steps[0].target.rowCount"), Optional.of(6), Optional.of(41)),
            readContext);

    assertEquals(
        java.util.Optional.of("steps[0].target.rowCount"),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(problem).jsonPath());
    assertEquals(
        java.util.Optional.of(6),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(problem).jsonLine());
    assertEquals(
        java.util.Optional.of(41),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(problem).jsonColumn());

    GridGrindProblemDetail.Problem lineColumnProblem =
        GridGrindProblems.fromException(
            badRequest(Optional.empty(), Optional.of(9), Optional.of(4)), readContext);
    GridGrindProblemDetail.Problem unavailableProblem =
        GridGrindProblems.fromException(
            badRequest(Optional.of("steps[0]"), Optional.empty(), Optional.empty()), readContext);
    GridGrindProblemDetail.Problem partiallyUnavailableProblem =
        GridGrindProblems.fromException(
            badRequest(Optional.of("steps[0]"), Optional.of(11), Optional.empty()), readContext);

    assertEquals(
        java.util.Optional.empty(),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(lineColumnProblem)
            .jsonPath());
    assertEquals(
        java.util.Optional.of(9),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(lineColumnProblem)
            .jsonLine());
    assertEquals(
        java.util.Optional.of(4),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(lineColumnProblem)
            .jsonColumn());
    assertEquals(
        java.util.Optional.empty(),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(unavailableProblem)
            .jsonLine());
    assertEquals(
        java.util.Optional.empty(),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(unavailableProblem)
            .jsonColumn());
    assertEquals(
        java.util.Optional.empty(),
        DefaultGridGrindRequestExecutorTestSupport.readRequestContext(partiallyUnavailableProblem)
            .jsonLine());
  }

  @Test
  void enrichesExecuteCalculationContextFromFormulaExceptions() {
    GridGrindProblemDetail.Problem problem =
        GridGrindProblems.fromException(
            new InvalidFormulaException("Budget", "B1", "SUM(", "bad formula", null),
            new ProblemContext.ExecuteCalculation.Preflight(
                ProblemContextRequestSurfaces.RequestShape.known("NEW", "SAVE_AS"),
                ProblemContextWorkbookSurfaces.ProblemLocation.unknown()));

    assertEquals("CALCULATION_PREFLIGHT", problem.context().type());
    assertEquals(
        java.util.Optional.of("Budget"),
        DefaultGridGrindRequestExecutorTestSupport.calculationPreflightContext(problem)
            .sheetName()
            .map(dev.erst.gridgrind.core.vocabulary.WireString::value));
    assertEquals(
        java.util.Optional.of("B1"),
        DefaultGridGrindRequestExecutorTestSupport.calculationPreflightContext(problem).address());
    assertEquals(
        java.util.Optional.of("SUM("),
        DefaultGridGrindRequestExecutorTestSupport.calculationPreflightContext(problem).formula());
  }

  @Test
  void leavesAllPassthroughContextsUnchanged() {
    RuntimeException exception = new RuntimeException("test");

    ProblemContext.ParseArguments parseArguments =
        new ProblemContext.ParseArguments(
            ProblemContextRequestSurfaces.HostArgument.named("--request"));
    ProblemContext.ValidateRequest validateRequest =
        new ProblemContext.ValidateRequest(ProblemContextRequestSurfaces.RequestShape.unknown());
    ProblemContext.OpenWorkbook openWorkbook =
        new ProblemContext.OpenWorkbook(
            ProblemContextRequestSurfaces.RequestShape.known("EXISTING", "NONE"),
            ProblemContextWorkbookSurfaces.WorkbookReference.existingFile("/tmp/source.xlsx"),
            java.util.Optional.empty());
    ProblemContext.PersistWorkbook persistWorkbook =
        new ProblemContext.PersistWorkbook(
            ProblemContextRequestSurfaces.RequestShape.known("NEW", "SAVE_AS"),
            ProblemContextWorkbookSurfaces.PersistenceReference.saveAs("/tmp/output.xlsx"));
    ProblemContext.ExecuteRequest executeRequest =
        new ProblemContext.ExecuteRequest(
            ProblemContextRequestSurfaces.RequestShape.known("NEW", "NONE"));
    ProblemContext.WriteResponse writeResponse =
        new ProblemContext.WriteResponse(
            ProblemContextRequestSurfaces.ResponseOutput.responseFile("/tmp/response.json"));
    ProblemContext.ExecuteStep executeStep =
        new ProblemContext.ExecuteStep(
            ProblemContextRequestSurfaces.RequestShape.unknown(),
            new ProblemContextWorkbookSurfaces.StepReference(
                0, new StepId("step-0"), "MUTATION", "SET_CELL"),
            ProblemContextWorkbookSurfaces.ProblemLocation.unknown());

    assertSame(parseArguments, GridGrindProblems.enrichContext(parseArguments, exception));
    assertSame(validateRequest, GridGrindProblems.enrichContext(validateRequest, exception));
    assertSame(openWorkbook, GridGrindProblems.enrichContext(openWorkbook, exception));
    assertSame(persistWorkbook, GridGrindProblems.enrichContext(persistWorkbook, exception));
    assertSame(executeRequest, GridGrindProblems.enrichContext(executeRequest, exception));
    assertSame(writeResponse, GridGrindProblems.enrichContext(writeResponse, exception));
    assertEquals(executeStep, GridGrindProblems.enrichContext(executeStep, exception));

    ProblemContext.ExecuteCalculation calculation =
        new ProblemContext.ExecuteCalculation.Preflight(
            ProblemContextRequestSurfaces.RequestShape.known("NEW", "NONE"),
            ProblemContextWorkbookSurfaces.ProblemLocation.unknown());
    assertSame(
        calculation, GridGrindProblems.enrichContext(calculation, new AssertionError("boom")));
    assertSame(
        executeStep, GridGrindProblems.enrichContext(executeStep, new AssertionError("boom")));
  }

  @Test
  void fallsBackToAnonymousTypeNameAndReturnsSinglePublicCause() {
    Throwable anonymous =
        new Throwable(" ") {
          @Override
          public Throwable getCause() {
            return this;
          }
        };

    assertTrue(GridGrindProblems.messageFor(anonymous).contains("$"));
    assertEquals(1, GridGrindProblems.causesFor(anonymous).size());
    assertEquals(
        GridGrindProblemCode.INTERNAL_ERROR,
        GridGrindProblems.causesFor(anonymous).getFirst().code());

    ProblemContext.ReadRequest readContext =
        new ProblemContext.ReadRequest(
            ProblemContextRequestSurfaces.RequestInput.requestFile("/tmp/request.json"),
            ProblemContextRequestSurfaces.JsonLocation.unavailable());
    assertSame(readContext, GridGrindProblems.enrichContext(readContext, anonymous));
  }

  @Test
  void persistenceCollisionMessagesExplainSaveAsWriteOwnership() {
    ProblemContext.PersistWorkbook context =
        new ProblemContext.PersistWorkbook(
            ProblemContextRequestSurfaces.RequestShape.known("NEW", "SAVE_AS"),
            ProblemContextWorkbookSurfaces.PersistenceReference.saveAs("/tmp/output.xlsx"));

    GridGrindProblemDetail.Problem problem =
        GridGrindProblems.fromException(
            new FileAlreadyExistsException("/tmp/output.xlsx"), context);

    assertEquals(GridGrindProblemCode.IO_ERROR, problem.code());
    assertEquals(
        "Could not write workbook to /tmp/output.xlsx: already exists; SAVE_AS.ifExists=REJECT"
            + " requires a new destination path. Approve an existing destination digest to use"
            + " ifExists=REPLACE_EXISTING.",
        problem.message());
    assertEquals(problem.message(), problem.causes().getFirst().message());
  }

  @Test
  void persistenceCollisionFallsBackToRawFilesystemMessageWhenNoSaveAsPathExists() {
    ProblemContext.PersistWorkbook context =
        new ProblemContext.PersistWorkbook(
            ProblemContextRequestSurfaces.RequestShape.known("EXISTING", "OVERWRITE"),
            ProblemContextWorkbookSurfaces.PersistenceReference.overwrite("/tmp/source.xlsx"));

    GridGrindProblemDetail.Problem problem =
        GridGrindProblems.fromException(
            new FileAlreadyExistsException("/tmp/source.xlsx"), context);

    assertEquals("/tmp/source.xlsx", problem.message());
    assertEquals(problem.message(), problem.causes().getFirst().message());
  }

  private static InvalidRequestShapeException badShape(
      Optional<String> jsonPath, Optional<Integer> jsonLine, Optional<Integer> jsonColumn) {
    return new InvalidRequestShapeException(
        new MessageShape("bad shape", jsonPath),
        jsonPath,
        jsonLine,
        jsonColumn,
        new IllegalArgumentException("bad"));
  }

  private static InvalidRequestException badRequest(
      Optional<String> jsonPath, Optional<Integer> jsonLine, Optional<Integer> jsonColumn) {
    return new InvalidRequestException(
        new MessageInvariant("bad request", jsonPath),
        jsonPath,
        jsonLine,
        jsonColumn,
        new IllegalArgumentException("bad"));
  }
}
