package dev.erst.gridgrind.cli.command;

import static dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertThrows;

import dev.erst.gridgrind.cli.io.CliResponseReservation;
import dev.erst.gridgrind.cli.render.GridGrindCliJson;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.ResponseReservationFailure;
import dev.erst.gridgrind.core.result.CommandError;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.core.result.WorkbookResults;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.attribute.PosixFilePermission;
import java.util.List;
import java.util.Set;
import java.util.concurrent.atomic.AtomicInteger;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.condition.EnabledOnOs;
import org.junit.jupiter.api.condition.OS;
import org.junit.jupiter.api.io.TempDir;

/** Verifies response-file reservation blocks execution before any workbook side effect. */
class GridGrindCliResponseReservationTest {
  @TempDir Path temporaryDirectory;

  @Test
  void existingResponsePathPreventsWorkbookExecutionAndLeavesEveryTargetUntouched()
      throws Exception {
    Path responsePath = temporaryDirectory.resolve("response.json");
    Files.writeString(responsePath, "sentinel\n");
    AtomicInteger executorCalls = new AtomicInteger();
    GridGrindCli cli =
        GridGrindCli.forTesting((request, bindings, progress) -> {
          executorCalls.incrementAndGet();
          return raiseInjectedFailure(
              new AssertionError("response reservation must prevent execution"));
        });
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        cli.run(
            new String[] {
              "run",
              "--request",
              "-",
              "--execution-root",
              temporaryDirectory.toString(),
              "--response",
              responsePath.toString(),
              "--grant",
              CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
            },
            new ByteArrayInputStream(
                """
                {
                  "protocolVersion": 1,
                  "source": { "type": "NEW" },
                  "persistence": { "type": "SAVE_AS", "path": "output.xlsx", "ifExists": "REJECT" },
                  "steps": []
                }
                """
                    .getBytes(StandardCharsets.UTF_8)),
            stdout,
            stderr);

    assertEquals(2, exitCode);
    var error = GridGrindCliJson.readBytes(stdout.toByteArray(), CommandError.class);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, error.primaryProblem().code());
    assertEquals(
        "Choose a new --response path or remove the existing file.",
        error.primaryProblem().resolution());
    assertEquals(0, executorCalls.get());
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertEquals("sentinel\n", Files.readString(responsePath));
    assertFalse(Files.exists(temporaryDirectory.resolve("output.xlsx")));
  }

  @Test
  void leadingUtf8BomSurvivesAsOneStructuredExecutionWarning() throws Exception {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    byte[] body =
        """
        {
          "protocolVersion": 1,
          "source": { "type": "NEW" },
          "persistence": { "type": "NONE" },
          "steps": []
        }
        """
            .getBytes(StandardCharsets.UTF_8);
    byte[] withBom = new byte[body.length + 3];
    withBom[0] = (byte) 0xEF;
    withBom[1] = (byte) 0xBB;
    withBom[2] = (byte) 0xBF;
    System.arraycopy(body, 0, withBom, 3, body.length);
    Path grantPath = CliGrantFixtureSupport.noPublication(List.of());

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "-",
                  "--execution-root",
                  temporaryDirectory.toString(),
                  "--grant",
                  grantPath.toString()
                },
                new ByteArrayInputStream(withBom),
                stdout,
                stderr);

    dev.erst.gridgrind.core.result.WorkbookResult.Success response =
        org.junit.jupiter.api.Assertions.assertInstanceOf(
            dev.erst.gridgrind.core.result.WorkbookResult.Success.class,
            dev.erst.gridgrind.json.codec.GridGrindJson.readWorkbookResult(stdout.toByteArray()));
    assertEquals(0, exitCode);
    assertEquals(1, response.warnings().size());
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindWarningCode.UTF8_BOM_IGNORED,
        response.warnings().getFirst().code());
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
  }

  @Test
  void leadingUtf8BomSurvivesAsOneStructuredDoctorWarning() throws Exception {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    byte[] body =
        """
        {
          "protocolVersion": 1,
          "source": { "type": "NEW" },
          "persistence": { "type": "NONE" },
          "steps": []
        }
        """
            .getBytes(StandardCharsets.UTF_8);
    byte[] withBom = new byte[body.length + 3];
    withBom[0] = (byte) 0xEF;
    withBom[1] = (byte) 0xBB;
    withBom[2] = (byte) 0xBF;
    System.arraycopy(body, 0, withBom, 3, body.length);

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "doctor", "--request", "-", "--execution-root", temporaryDirectory.toString()
                },
                new ByteArrayInputStream(withBom),
                stdout,
                stderr);

    dev.erst.gridgrind.core.problem.RequestDoctorReport report =
        dev.erst.gridgrind.json.codec.GridGrindJson.readRequestDoctorReport(stdout.toByteArray());
    assertEquals(0, exitCode);
    assertEquals(1, report.warnings().size());
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindWarningCode.UTF8_BOM_IGNORED,
        report.warnings().getFirst().code());
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
  }

  @Test
  void reservationClassifiesUnwritableParents() throws Exception {
    Path parentFile = Files.createTempFile(temporaryDirectory, "response-parent-", ".txt");
    CliResponseReservation.ResponseReservationException unwritable =
        assertThrows(
            CliResponseReservation.ResponseReservationException.class,
            () -> CliResponseReservation.reserve(parentFile.resolve("response.json")));
    assertEquals(ResponseReservationFailure.UNWRITABLE, unwritable.reason());
  }

  @Test
  @EnabledOnOs({OS.LINUX, OS.MAC})
  void reservesNoResponseInAnExistingReadOnlyParent() throws Exception {
    Path readOnlyDirectory = Files.createDirectory(temporaryDirectory.resolve("read-only"));
    Files.setPosixFilePermissions(
        readOnlyDirectory,
        Set.of(
            PosixFilePermission.OWNER_READ,
            PosixFilePermission.OWNER_EXECUTE,
            PosixFilePermission.GROUP_READ,
            PosixFilePermission.GROUP_EXECUTE,
            PosixFilePermission.OTHERS_READ,
            PosixFilePermission.OTHERS_EXECUTE));
    try (java.io.Closeable _ =
        () -> {
          Files.setPosixFilePermissions(
              readOnlyDirectory,
              Set.of(
                  PosixFilePermission.OWNER_READ,
                  PosixFilePermission.OWNER_WRITE,
                  PosixFilePermission.OWNER_EXECUTE));
        }) {
      CliResponseReservation.ResponseReservationException denied =
          assertThrows(
              CliResponseReservation.ResponseReservationException.class,
              () -> CliResponseReservation.reserve(readOnlyDirectory.resolve("response.json")));
      assertEquals(ResponseReservationFailure.UNWRITABLE, denied.reason());
      var stdout = new ByteArrayOutputStream();
      var stderr = new ByteArrayOutputStream();
      int exitCode = runWithResponse(readOnlyDirectory.resolve("response.json"), stdout, stderr);
      assertEquals(2, exitCode);
      var problem =
          GridGrindCliJson.readBytes(stdout.toByteArray(), CommandError.class).primaryProblem();
      assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, problem.code());
      assertEquals(
          "Choose a writable --response path whose parent directory already exists.",
          problem.resolution());
      assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    }
  }

  @Test
  void reservationRefusalDoesNotNeedStderr() throws Exception {
    Path responsePath = temporaryDirectory.resolve("existing-response.json");
    Files.writeString(responsePath, "sentinel\n");
    int exitCode =
        runWithResponse(responsePath, new ByteArrayOutputStream(), failingOutputStream());
    assertEquals(2, exitCode);
    assertEquals("sentinel\n", Files.readString(responsePath));
  }

  private int runWithResponse(Path response, OutputStream stdout, OutputStream stderr)
      throws IOException {
    return new GridGrindCli()
        .run(
            new String[] {
              "run",
              "--request",
              "-",
              "--execution-root",
              temporaryDirectory.toString(),
              "--response",
              response.toString(),
              "--grant",
              CliGrantFixtureSupport.noPublication(List.of()).toString()
            },
            new ByteArrayInputStream(validRequestBytes()),
            stdout,
            stderr);
  }

  @Test
  void executionAndDoctorResponsesRetainBomWarningsWhenTheirPrimaryResultIsInvalid()
      throws Exception {
    GridGrindCli failingCli =
        GridGrindCli.forTesting((request, bindings, progress) ->
            CliExecutionFailureSupport.failureBeforeExecution(
                request.plan(), new IllegalStateException("failed")));
    ByteArrayOutputStream executionStdout = new ByteArrayOutputStream();
    int executionExitCode =
        failingCli.run(
            new String[] {
              "run",
              "--request",
              "-",
              "--execution-root",
              temporaryDirectory.toString(),
              "--grant",
              CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
            },
            new ByteArrayInputStream(withBom(validRequestBytes())),
            executionStdout,
            new ByteArrayOutputStream());
    WorkbookResult.Failure failure =
        assertInstanceOf(
            WorkbookResult.Failure.class,
            dev.erst.gridgrind.json.codec.GridGrindJson.readWorkbookResult(
                executionStdout.toByteArray()));
    assertEquals(1, executionExitCode);
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindWarningCode.UTF8_BOM_IGNORED,
        failure.warnings().getFirst().code());

    ByteArrayOutputStream doctorStdout = new ByteArrayOutputStream();
    int doctorExitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "doctor", "--request", "-", "--execution-root", temporaryDirectory.toString()
                },
                new ByteArrayInputStream(withBom("{}".getBytes(StandardCharsets.UTF_8))),
                doctorStdout,
                new ByteArrayOutputStream());
    dev.erst.gridgrind.core.problem.RequestDoctorReport doctor =
        dev.erst.gridgrind.json.codec.GridGrindJson.readRequestDoctorReport(
            doctorStdout.toByteArray());
    assertEquals(1, doctorExitCode);
    assertFalse(doctor.valid());
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindWarningCode.UTF8_BOM_IGNORED,
        doctor.warnings().getFirst().code());
  }

  @Test
  void invalidTempRootReturnsOnStdoutBeforeBindingConstruction() throws Exception {
    Path tempRootFile = Files.createTempFile(temporaryDirectory, "not-a-directory-", ".tmp");
    Path responsePath = temporaryDirectory.resolve("response.json");
    AtomicInteger executorCalls = new AtomicInteger();
    GridGrindCli cli =
        GridGrindCli.forTesting((request, bindings, progress) -> {
          executorCalls.incrementAndGet();
          return WorkbookResults.success(
              java.util.List.of(), java.util.List.of(), java.util.List.of());
        });

    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int exitCode =
        cli.run(
            new String[] {
              "run",
              "--request",
              "-",
              "--execution-root",
              temporaryDirectory.toString(),
              "--temp-root",
              tempRootFile.toString(),
              "--response",
              responsePath.toString(),
              "--grant",
              CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
            },
            new ByteArrayInputStream(validRequestBytes()),
            stdout,
            stderr);

    assertEquals(2, exitCode);
    assertEquals(0, executorCalls.get());
    assertEquals(0, stderr.size());
    assertFalse(Files.exists(responsePath));
    var problem =
        GridGrindCliJson.readBytes(stdout.toByteArray(), CommandError.class).primaryProblem();
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, problem.code());
    assertEquals("--temp-root must name an existing directory", problem.message());
  }

  private static byte[] validRequestBytes() {
    return """
    {
      "protocolVersion": 1,
      "source": { "type": "NEW" },
      "persistence": { "type": "NONE" },
      "steps": []
    }
    """
        .getBytes(StandardCharsets.UTF_8);
  }

  private static byte[] withBom(byte[] body) {
    byte[] withBom = new byte[body.length + 3];
    withBom[0] = (byte) 0xEF;
    withBom[1] = (byte) 0xBB;
    withBom[2] = (byte) 0xBF;
    System.arraycopy(body, 0, withBom, 3, body.length);
    return withBom;
  }

  private static OutputStream failingOutputStream() {
    return new OutputStream() {
      @Override
      public void write(int ignored) throws IOException {
        throw new IOException("test output failure");
      }
    };
  }
}
