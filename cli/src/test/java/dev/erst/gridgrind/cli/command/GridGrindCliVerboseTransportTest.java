package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.cli.io.CliPrimaryOutputException;
import dev.erst.gridgrind.cli.io.CliProgressJsonlSink;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.result.ExecutionProgressEvent;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import org.junit.jupiter.api.Test;

/** Verifies that verbose progress and transport notices share the JSONL stderr channel. */
class GridGrindCliVerboseTransportTest extends GridGrindCliTestSupport {
  @Test
  void responseReservationRefusalHasNoVerboseProgress(
      @org.junit.jupiter.api.io.TempDir Path responseDirectory) throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--response", responseDirectory.toString()),
                new ByteArrayInputStream(
                    requestJson(
                            "{ \"type\": \"NEW\" }",
                            "{ \"type\": \"NONE\" }",
                            verboseExecutionJson(),
                            emptyFormulaEnvironmentJson(),
                            "[]")
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    assertEquals(2, exitCode);
    assertEquals(
        GridGrindProblemCode.INVALID_ARGUMENTS,
        commandError(stdout.toByteArray()).primaryProblem().code());
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
  }

  @Test
  void verboseProgressStaysCompactUnderPrettyAndDoesNotEchoSecrets() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    String sentinel = "progress-secret-sentinel";

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments("--pretty"),
                new ByteArrayInputStream(
                    requestJson(
                            """
                            {
                              "type": "EXISTING",
                              "path": "missing.xlsx",
                              "security": { "passwordRef": { "id": "source-open-password" } }
                            }
                            """,
                            "{ \"type\": \"NONE\" }",
                            verboseExecutionJson(),
                            emptyFormulaEnvironmentJson(),
                            "[]")
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    java.util.List<String> progressLines = stderr.toString(StandardCharsets.UTF_8).lines().toList();

    assertEquals(1, exitCode);
    assertTrue(stdout.toString(StandardCharsets.UTF_8).contains("\n  \"status\""));
    assertFalse(progressLines.isEmpty());
    assertTrue(
        progressLines.stream().allMatch(line -> line.startsWith("{") && !line.contains("\n")));
    assertTrue(
        progressLines.stream()
            .map(GridGrindCliTestSupport::readProgressEvent)
            .allMatch(event -> event.status() != null && event.category() != null));
    assertFalse(stderr.toString(StandardCharsets.UTF_8).contains(sentinel));
    assertFalse(stderr.toString(StandardCharsets.UTF_8).contains("\"detail\""));
  }

  @Test
  void progressSinkFailsClosedWhenStderrCannotAcceptJsonl() throws IOException {
    IOException failure = new IOException("stderr unavailable");
    try (OutputStream unavailable =
        new OutputStream() {
          @Override
          public void write(int ignored) throws IOException {
            throw failure;
          }
        }) {
      CliPrimaryOutputException exception =
          assertThrows(
              CliPrimaryOutputException.class,
              () ->
                  new CliProgressJsonlSink(unavailable)
                      .emit(
                          ExecutionProgressEvent.started(
                              "2026-08-20T17:00:00Z",
                              ExecutionProgressEvent.Category.PLAN,
                              java.util.Optional.empty(),
                              java.util.Optional.empty())));

      assertSame(failure, exception.getCause());
    }
  }
}
