package dev.erst.gridgrind.cli;

import static dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;

import dev.erst.gridgrind.cli.command.CliUnexpectedFailureSupport;
import dev.erst.gridgrind.cli.command.GridGrindCliTestSupport;
import dev.erst.gridgrind.cli.io.CliPrimaryOutputException;
import dev.erst.gridgrind.cli.render.CliTransportNotice;
import dev.erst.gridgrind.cli.render.GridGrindCliJson;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.result.CommandError;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Optional;
import java.util.concurrent.atomic.AtomicInteger;
import org.junit.jupiter.api.Test;

/** Last-resort failures retain the canonical command error on stdout only. */
class CliUnexpectedFailureSupportTest extends GridGrindCliTestSupport {
  @Test
  void appConvertsRunnerCrashesIntoACommandErrorOnStdout() throws IOException {
    AtomicInteger observedExitCode = new AtomicInteger(-1);
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    App app =
        new App(
            () -> (args, stdin, out, err) -> raiseInjectedFailure(new IOException("source-secret")),
            observedExitCode::set);

    app.run(new String[] {"help"}, new ByteArrayInputStream(new byte[0]), stdout, stderr);

    CommandError error = commandErrorOnStdout(stdout, stderr);
    assertEquals(1, observedExitCode.get());
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, error.primaryProblem().code());
    assertFalse(new String(stdout.toByteArray(), StandardCharsets.UTF_8).contains("source-secret"));
  }

  @Test
  void responseFileFailureRecoversTheCommandErrorOnStdoutAndEmitsOneNotice() throws IOException {
    Path responseDirectory = Files.createTempDirectory("gridgrind-unexpected-dir-");
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        CliUnexpectedFailureSupport.emit(
            new String[] {"help", "--response", responseDirectory.toString()},
            Optional.of(responseDirectory),
            false,
            stdout,
            stderr,
            new IllegalStateException("secret"));

    CommandError error = commandError(stdout.toByteArray());
    CliTransportNotice notice =
        GridGrindCliJson.readBytes(stderr.toByteArray(), CliTransportNotice.class);
    assertEquals(1, exitCode);
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, error.primaryProblem().code());
    assertEquals(CliTransportNotice.Destination.STDOUT, notice.wroteTo());
  }

  @Test
  void unexpectedFailureDoesNotRetryWhenPrimaryStdoutIsUnavailable() throws Exception {
    AtomicInteger writeAttempts = new AtomicInteger();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        CliUnexpectedFailureSupport.emit(
            new String[] {"help"},
            Optional.empty(),
            false,
            failingOutputStream(writeAttempts),
            stderr,
            new IllegalStateException("secret"));

    assertEquals(1, exitCode);
    assertEquals(1, writeAttempts.get());
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
  }

  @Test
  void appDoesNotRetryAPrimaryOutputFailure() {
    AtomicInteger observedExitCode = new AtomicInteger(-1);
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    App app =
        new App(
            () ->
                (args, stdin, out, err) ->
                    raiseInjectedFailure(
                        new CliPrimaryOutputException(new IOException("output unavailable"))),
            observedExitCode::set);

    app.run(new String[] {"help"}, new ByteArrayInputStream(new byte[0]), stdout, stderr);

    assertEquals(1, observedExitCode.get());
    assertEquals("", stdout.toString(StandardCharsets.UTF_8));
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
  }

  private static OutputStream failingOutputStream(AtomicInteger writeAttempts) {
    return new OutputStream() {
      @Override
      public void write(int ignored) throws IOException {
        writeAttempts.incrementAndGet();
        throw new IOException("test output failure");
      }
    };
  }
}
