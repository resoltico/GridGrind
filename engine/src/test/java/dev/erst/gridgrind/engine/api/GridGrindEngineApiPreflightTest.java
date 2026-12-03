package dev.erst.gridgrind.engine.api;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.grant.AcceptancePolicy;
import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.IOException;
import java.io.OutputStream;
import java.io.UncheckedIOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.concurrent.atomic.AtomicReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Verifies production API preflight behavior across tolerant diagnostics and execution modes. */
class GridGrindEngineApiPreflightTest {
  @TempDir Path temporaryDirectory;

  @Test
  void oneAdmissionMayEnterOnlyOneBoundInvocation() throws IOException {
    var plan = GridGrindJson.readRequest(minimalRequest());
    var admitted = assertInstanceOf(GridGrindAdmission.Admitted.class, GridGrindEngine.admit(plan));
    assertTrue(admitted.report().valid());
    assertTrue(GridGrindEngine.requestDoctor().diagnose(admitted, inputs()).valid());
    org.junit.jupiter.api.Assertions.assertThrows(
        IllegalStateException.class,
        () ->
            GridGrindEngine.requestExecutor()
                .execute(admitted, inputs(), GridGrindProgressSink.NOOP));
    assertInstanceOf(
        WorkbookResult.Success.class, GridGrindEngine.requestExecutor().execute(plan, inputs()));
  }

  @Test
  void productionDoctorUsesTheSameStaticCoreForTolerantAnalyses() {
    GridGrindRequestDoctor doctor = GridGrindEngine.requestDoctor();
    ProblemContextRequestSurfaces.RequestInput requestInput =
        ProblemContextRequestSurfaces.RequestInput.standardInput();

    RequestDoctorReport clean =
        doctor.diagnose(
            GridGrindJson.analyzeRequest(minimalRequest().getBytes(StandardCharsets.UTF_8)),
            requestInput);
    RequestDoctorReport cleanWithInputs =
        doctor.diagnose(
            GridGrindJson.analyzeRequest(minimalRequest().getBytes(StandardCharsets.UTF_8)),
            requestInput,
            inputs());
    RequestDoctorReport staticallyInvalid =
        doctor.diagnose(
            GridGrindJson.analyzeRequest(
                staticTargetMismatchRequest().getBytes(StandardCharsets.UTF_8)),
            requestInput);
    RequestDoctorReport structurallyInvalid =
        doctor.diagnose(
            GridGrindJson.analyzeRequest(
                "{\"protocolVersion\":1}".getBytes(StandardCharsets.UTF_8)),
            requestInput,
            inputs());

    assertTrue(clean.valid());
    assertTrue(cleanWithInputs.valid());
    assertFalse(staticallyInvalid.valid());
    assertEquals(
        GridGrindProblemCode.INVALID_REQUEST, staticallyInvalid.problems().getFirst().code());
    assertFalse(structurallyInvalid.valid());
    assertTrue(structurallyInvalid.summary().isEmpty());
  }

  @Test
  void productionExecutorReportsWorkbookOpenFailuresForFullAndEventReads() throws IOException {
    GridGrindRequestExecutor executor = GridGrindEngine.requestExecutor();
    Path sourcePath = temporaryDirectory.resolve("source.xlsx");
    createWorkbook(sourcePath);
    AtomicReference<Boolean> fullSourceDeleted = new AtomicReference<>(false);
    WorkbookResult.Success fullSuccess =
        assertInstanceOf(
            WorkbookResult.Success.class,
            executor.execute(
                GridGrindJson.readRequest(
                    existingSourceRequest("FULL_XSSF").getBytes(StandardCharsets.UTF_8)),
                inputs(),
                deleteSourceAfterPreflight(sourcePath, fullSourceDeleted)));

    createWorkbook(sourcePath);
    AtomicReference<Boolean> eventReadSourceDeleted = new AtomicReference<>(false);
    WorkbookResult.Success eventReadSuccess =
        assertInstanceOf(
            WorkbookResult.Success.class,
            executor.execute(
                GridGrindJson.readRequest(
                    existingSourceRequest("EVENT_READ").getBytes(StandardCharsets.UTF_8)),
                inputs(),
                deleteSourceAfterPreflight(sourcePath, eventReadSourceDeleted)));

    assertEquals(
        0,
        assertInstanceOf(
                dev.erst.gridgrind.core.result.ExecutionJournal.Outcome.Succeeded.class,
                fullSuccess.journal().outcome())
            .completedStepCount());
    assertEquals(
        0,
        assertInstanceOf(
                dev.erst.gridgrind.core.result.ExecutionJournal.Outcome.Succeeded.class,
                eventReadSuccess.journal().outcome())
            .completedStepCount());
    assertTrue(fullSourceDeleted.get());
    assertTrue(eventReadSourceDeleted.get());
  }

  @Test
  void productionExecutorUsesTheDoctorOrderedPrimaryPreflightProblem() {
    RequestIntake analysis =
        GridGrindJson.analyzeRequest(preflightFailureRequest().getBytes(StandardCharsets.UTF_8));
    ProblemContextRequestSurfaces.RequestInput requestInput =
        ProblemContextRequestSurfaces.RequestInput.standardInput();
    GridGrindRequestDoctor doctor = GridGrindEngine.requestDoctor();
    RequestDoctorReport doctorReport = doctor.diagnose(analysis, requestInput, inputs());
    WorkbookResult.Failure executionFailure =
        assertInstanceOf(
            WorkbookResult.Failure.class,
            GridGrindEngine.requestExecutor().execute(analysis, inputs()));

    assertFalse(doctorReport.valid());
    assertEquals(doctorReport.primaryProblem().orElseThrow(), executionFailure.problem());
    assertEquals(
        "steps[0].action.rows.cells[0][0].value.path",
        assertInstanceOf(
                dev.erst.gridgrind.core.problem.ProblemContext.ResolveInputs.class,
                executionFailure.problem().context())
            .json()
            .orElseThrow()
            .jsonPathValue()
            .orElseThrow());
  }

  private GridGrindRequestInputs inputs() {
    return new GridGrindRequestInputs(
        temporaryDirectory,
        temporaryDirectory.resolve("temp-root"),
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(
                new ExecutionGrant.ReadAuthority.File(temporaryDirectory.resolve("source.xlsx"))),
            List.of("SET_RANGE"),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.None(),
            List.of(),
            AcceptancePolicy.minimum()));
  }

  private static String minimalRequest() {
    return """
    {
      "protocolVersion": 1,
      "source": { "type": "NEW" },
      "persistence": { "type": "NONE" },
      "steps": []
    }
    """;
  }

  private static String staticTargetMismatchRequest() {
    return """
    {
      "protocolVersion": 1,
      "source": { "type": "NEW" },
      "persistence": { "type": "NONE" },
      "steps": [
        {
          "stepId": "set-value",
          "target": { "type": "WORKBOOK_CURRENT" },
          "action": { "type": "SET_CELL", "value": { "type": "NUMBER", "value": 1.0 } }
        }
      ]
    }
    """;
  }

  private static String existingSourceRequest(String mode) {
    return """
    {
      "protocolVersion": 1,
      "source": { "type": "EXISTING", "path": "source.xlsx" },
      "persistence": { "type": "NONE" },
      "execution": {
        "mode": { "type": "%s" },
        "journal": { "level": "VERBOSE" }
      },
      "steps": []
    }
    """
        .formatted(mode);
  }

  private static String preflightFailureRequest() {
    return """
    {
      "protocolVersion": 1,
      "source": { "type": "NEW" },
      "persistence": { "type": "NONE" },
      "steps": [
        {
          "stepId": "set-values",
          "target": { "type": "RANGE_BY_RANGE", "sheetName": "Budget", "range": "A1:B1" },
          "action": {
            "type": "SET_RANGE",
            "rows": {
              "type": "TYPED",
              "cells": [[
                { "type": "TEXT", "value": { "type": "UTF8_FILE", "path": "missing-first.txt" } },
                { "type": "TEXT", "value": { "type": "UTF8_FILE", "path": "missing-second.txt" } }
              ]]
            }
          }
        }
      ]
    }
    """;
  }

  private static GridGrindProgressSink deleteSourceAfterPreflight(
      Path sourcePath, AtomicReference<Boolean> sourceDeleted) {
    return event -> {
      if (event.category()
              == dev.erst.gridgrind.core.result.ExecutionProgressEvent.Category.RESOLVE_INPUTS
          && event.status()
              == dev.erst.gridgrind.core.result.ExecutionProgressEvent.Status.SUCCEEDED) {
        try {
          Files.delete(sourcePath);
          sourceDeleted.set(true);
        } catch (IOException exception) {
          throw new UncheckedIOException(exception);
        }
      }
    };
  }

  private static void createWorkbook(Path path) throws IOException {
    try (XSSFWorkbook workbook = new XSSFWorkbook();
        OutputStream output = Files.newOutputStream(path)) {
      workbook.createSheet("Budget");
      workbook.write(output);
    }
  }
}
