package dev.erst.gridgrind.cli;

import static org.junit.jupiter.api.Assertions.*;

import dev.erst.gridgrind.cli.command.GridGrindCli;
import dev.erst.gridgrind.core.grant.AcceptancePolicy;
import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.PrintStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.concurrent.atomic.AtomicReference;
import org.junit.jupiter.api.Test;

/** Tests for App process entry point and exit handler wiring. */
class AppTest {
  private static final String EMPTY_SUCCESS_REQUEST =
      """
      {
        "protocolVersion": 2,
        "source": { "type": "NEW" },
        "persistence": { "type": "NONE" },
        "execution": {
          "mode": {"type": "FULL_XSSF"},
          "journal": { "level": "NORMAL" },
          "calculation": {
            "strategy": { "type": "DO_NOT_CALCULATE" },
            "markRecalculateOnOpen": false
          }
        },
        "formulaEnvironment": {
          "externalWorkbooks": [],
          "missingWorkbookPolicy": "ERROR",
          "udfToolpacks": []
        },
        "steps": []
      }
      """;

  @Test
  void runDelegatesToCliAndDoesNotCallExitHandlerOnSuccess() throws IOException {
    AtomicInteger observedExitCode = new AtomicInteger(-1);
    AtomicReference<String> observedArgs = new AtomicReference<>();
    App app =
        new App(
            () ->
                (args, stdin, stdout, stderr) -> {
                  observedArgs.set(String.join(",", args));
                  return 0;
                },
            observedExitCode::set);

    app.run("run", "--request", "input.json");

    assertEquals("run,--request,input.json", observedArgs.get());
    assertEquals(-1, observedExitCode.get());
  }

  @Test
  void runCallsExitHandlerForNonZeroExitCodes() throws IOException {
    AtomicInteger observedExitCode = new AtomicInteger(-1);
    App app = new App(() -> (args, stdin, stdout, stderr) -> 3, observedExitCode::set);

    app.run(new String[0]);

    assertEquals(3, observedExitCode.get());
  }

  @Test
  void defaultConstructorInitializesWithProductionDefaults() {
    assertNotNull(new App());
  }

  @Test
  void runWithProductionCliWiringConsumesStdinAndWritesResponse() throws IOException {
    byte[] jsonRequest = EMPTY_SUCCESS_REQUEST.getBytes(StandardCharsets.UTF_8);
    java.io.ByteArrayOutputStream capturedOut = new java.io.ByteArrayOutputStream();
    java.io.ByteArrayOutputStream capturedErr = new java.io.ByteArrayOutputStream();
    AtomicInteger observedExitCode = new AtomicInteger(-1);
    Path workspace = Files.createTempDirectory("gridgrind-app-run-");
    Path grant = writeNoOpGrant();

    App app = new App(() -> new GridGrindCli()::run, observedExitCode::set);

    app.run(
        new String[] {
          "run",
          "--request",
          "-",
          "--execution-root",
          workspace.toString(),
          "--grant",
          grant.toString()
        },
        new ByteArrayInputStream(jsonRequest),
        capturedOut,
        capturedErr);

    WorkbookResult response = GridGrindJson.readWorkbookResult(capturedOut.toByteArray());

    assertEquals(-1, observedExitCode.get());
    assertInstanceOf(WorkbookResult.Success.class, response);
    assertTrue(capturedErr.toString(StandardCharsets.UTF_8).isBlank());
    Files.deleteIfExists(grant);
  }

  @Test
  void mainConsumesSystemStreamsAndWritesResponse() throws IOException {
    byte[] jsonRequest = EMPTY_SUCCESS_REQUEST.getBytes(StandardCharsets.UTF_8);
    SystemStreams originalStreams = captureCurrentSystemStreams();
    ByteArrayOutputStream capturedOut = new ByteArrayOutputStream();
    ByteArrayOutputStream capturedErr = new ByteArrayOutputStream();
    Path workspace = Files.createTempDirectory("gridgrind-app-main-");
    Path grant = writeNoOpGrant();
    try (PrintStream redirectedOut = new PrintStream(capturedOut, true, StandardCharsets.UTF_8);
        PrintStream redirectedErr = new PrintStream(capturedErr, true, StandardCharsets.UTF_8)) {
      System.setIn(new ByteArrayInputStream(jsonRequest));
      System.setOut(redirectedOut);
      System.setErr(redirectedErr);

      App.main(
          new String[] {
            "run",
            "--request",
            "-",
            "--execution-root",
            workspace.toString(),
            "--grant",
            grant.toString()
          });
    } finally {
      originalStreams.restore();
      Files.deleteIfExists(grant);
    }

    WorkbookResult response = GridGrindJson.readWorkbookResult(capturedOut.toByteArray());
    assertInstanceOf(WorkbookResult.Success.class, response);
    assertTrue(capturedErr.toString(StandardCharsets.UTF_8).isBlank());
  }

  private static SystemStreams captureCurrentSystemStreams() {
    return new SystemStreams(System.in, System.out, System.err);
  }

  private static Path writeNoOpGrant() throws IOException {
    Path grant = Files.createTempFile("gridgrind-app-grant-", ".json");
    Files.write(
        grant,
        dev.erst.gridgrind.json.codec.GridGrindJsonOutput.writeGrantBytes(
            new ExecutionGrant(
                16L * 1024 * 1024,
                List.of(),
                List.of(),
                new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
                new ExecutionGrant.PublicationAuthority.None(),
                List.of(),
                new AcceptancePolicy.MinimumOnly()),
            false));
    return grant;
  }

  /** Preserves and restores the mutable JVM-wide process streams during App entry-point tests. */
  private record SystemStreams(java.io.InputStream stdin, PrintStream stdout, PrintStream stderr) {
    void restore() {
      System.setIn(stdin);
      System.setOut(stdout);
      System.setErr(stderr);
    }
  }
}
