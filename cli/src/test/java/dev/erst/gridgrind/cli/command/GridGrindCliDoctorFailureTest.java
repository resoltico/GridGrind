package dev.erst.gridgrind.cli.command;

import static dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;

import dev.erst.gridgrind.cli.io.CliRequestReader;
import dev.erst.gridgrind.cli.io.CliResponseWriter;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestInput;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.engine.api.GridGrindRequestDoctor;
import dev.erst.gridgrind.engine.api.GridGrindRequestInputs;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Verifies that doctor-analysis runtime failures remain structured CLI reports. */
class GridGrindCliDoctorFailureTest extends GridGrindCliTestSupport {
  @Test
  void doctorRuntimeFailureUsesTheRequestRedactorAndReturnsAnInvalidReport(@TempDir Path workspace)
      throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    GridGrindCli cli =
        new GridGrindCli(
            (request, inputs, sink) ->
                raiseInjectedFailure(new AssertionError("doctor requests must not execute")),
            new FailingDoctor(),
            new CliRequestReader(),
            new CliResponseWriter());

    int exitCode =
        cli.run(
            new String[] {"doctor", "--request", "-", "--execution-root", workspace.toString()},
            new ByteArrayInputStream(
                minimalRequestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                    .getBytes(StandardCharsets.UTF_8)),
            stdout,
            ByteArrayOutputStream.nullOutputStream());

    RequestDoctorReport report = GridGrindJson.readRequestDoctorReport(stdout.toByteArray());
    assertEquals(1, exitCode);
    assertFalse(report.valid());
  }

  /** Doctor double that demonstrates containment of unexpected analysis failures. */
  private static final class FailingDoctor implements GridGrindRequestDoctor {
    @Override
    public RequestDoctorReport diagnose(RequestIntake analysis, RequestInput requestInput) {
      throw failure();
    }

    @Override
    public RequestDoctorReport diagnose(
        RequestIntake analysis, RequestInput requestInput, GridGrindRequestInputs inputs) {
      throw failure();
    }

    @Override
    public RequestDoctorReport diagnose(WorkbookPlan request) {
      throw failure();
    }

    @Override
    public RequestDoctorReport diagnose(WorkbookPlan request, GridGrindRequestInputs inputs) {
      throw failure();
    }

    private static IllegalStateException failure() {
      return new IllegalStateException("deliberate doctor failure");
    }
  }
}
