package dev.erst.gridgrind.cli.command;

import static dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure;
import static org.junit.jupiter.api.Assertions.*;
import static org.junit.jupiter.api.Assumptions.assumeTrue;

import dev.erst.gridgrind.core.problem.GridGrindProblemCategory;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.result.CommandError;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.attribute.PosixFileAttributeView;
import java.nio.file.attribute.PosixFilePermission;
import java.util.List;
import java.util.Optional;
import java.util.Set;
import java.util.UUID;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Argument and diagnostic-classification integration tests for GridGrindCli. */
class GridGrindCommandErrorClassificationTest extends GridGrindCliTestSupport {
  @Test
  void versionFlagRejectsTrailingExecutionFlags() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {"version", "--request", "ignored.json"},
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals(java.util.Optional.of("--request"), parseArgumentsContext(failure).argumentName());
  }

  @Test
  void helpFlagRejectsTrailingExecutionFlags() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {"help", "--request", "ignored.json"},
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals(java.util.Optional.of("--request"), parseArgumentsContext(failure).argumentName());
  }

  @Test
  void printRequestTemplateRejectsTrailingExecutionFlags() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {"template", "request", "--request", "ignored.json"},
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals(java.util.Optional.of("--request"), parseArgumentsContext(failure).argumentName());
  }

  @Test
  void printRecipeRejectsTrailingExecutionFlags() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {"recipe", "show", "ASSERTION", "--request", "ignored.json"},
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals(java.util.Optional.of("--request"), parseArgumentsContext(failure).argumentName());
  }

  @Test
  void returnsStructuredJsonErrorForInvalidArguments() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(new String[] {"--unknown"}, new ByteArrayInputStream(new byte[0]), stdout, stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals("cli", failure.command());
    assertEquals(java.util.Optional.of("--unknown"), parseArgumentsContext(failure).argumentName());
    assertEquals(
        "Unknown command: --unknown. Use gridgrind help.", failure.primaryProblem().message());
    assertEquals(
        "Use gridgrind help to inspect commands and supported options.",
        failure.primaryProblem().resolution());
  }

  @Test
  void returnsStructuredJsonErrorWhenArgumentValueIsMissing() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(java.util.Optional.of("--request"), parseArgumentsContext(failure).argumentName());
    assertEquals("Missing value for --request", failure.primaryProblem().message());
    assertEquals(
        "Supply a value immediately after the option.", failure.primaryProblem().resolution());
  }

  @Test
  void returnsStructuredJsonErrorWhenExecutionRootValueIsMissing() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "-",
                  "--execution-root",
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(
        java.util.Optional.of("--execution-root"), parseArgumentsContext(failure).argumentName());
    assertEquals("Missing value for --execution-root", failure.primaryProblem().message());
  }

  @Test
  void rejectsDuplicateArguments() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "a.json",
                  "--request",
                  "b.json",
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals("Duplicate argument: --request", failure.primaryProblem().message());
  }

  @Test
  void rejectsDuplicateResponseArguments() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {"run", "--response", "a.json", "--response", "b.json"},
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals("Duplicate argument: --response", failure.primaryProblem().message());
  }

  @Test
  void rejectsDuplicateExecutionRootArguments() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "-",
                  "--execution-root",
                  "a",
                  "--execution-root",
                  "b",
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals("Duplicate argument: --execution-root", failure.primaryProblem().message());
  }

  @Test
  void stdinExecutionRequiresExplicitExecutionRoot() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {"run", "--request", "-", "--grant", "grant.json"},
                new ByteArrayInputStream(
                    """
                    {
                      "protocolVersion": 1,
                      "source": { "type": "NEW" },
                      "persistence": { "type": "NONE" },
                      "execution": {
                        "mode": { "type": "FULL_XSSF" },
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
                    """
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(
        java.util.Optional.of("--execution-root"), parseArgumentsContext(failure).argumentName());
    assertTrue(failure.primaryProblem().message().contains("--execution-root"));
  }

  @Test
  void classifiesInvalidPathArgumentFailures() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "\0",
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals("run", failure.command());
  }

  @Test
  void classifiesIoErrorsWhenRequestFileCannotBeRead(@TempDir Path temp) throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path missingPath = temp.resolve("missing.json");

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  missingPath.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(1, exitCode);
    assertEquals(GridGrindProblemCode.IO_ERROR, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(Optional.of(missingPath.toString()), requestIntakeContext(failure).requestPath());
    assertEquals("Request file not found: " + missingPath, failure.primaryProblem().message());
  }

  @Test
  void classifiesIoErrorsWhenRequestPathIsDirectory() throws IOException {
    Path requestDirectory = Files.createTempDirectory("gridgrind-request-directory-");
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    try (java.io.Closeable _ = () -> Files.deleteIfExists(requestDirectory)) {
      int exitCode =
          new GridGrindCli()
              .run(
                  new String[] {
                    "run",
                    "--request",
                    requestDirectory.toString(),
                    "--grant",
                    CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                  },
                  new ByteArrayInputStream(new byte[0]),
                  stdout,
                  stderr);

      CommandError failure = commandErrorOnStdout(stdout, stderr);

      assertEquals(1, exitCode);
      assertEquals(GridGrindProblemCode.IO_ERROR, failure.primaryProblem().code());
      assertEquals("run", failure.command());
      assertEquals(
          "Request path is not a regular file: " + requestDirectory.toAbsolutePath().normalize(),
          failure.primaryProblem().message());
    }
  }

  @Test
  void classifiesIoErrorsWhenRequestFileIsUnreadable(@TempDir Path temp) throws IOException {
    assumeTrue(
        Files.getFileStore(temp).supportsFileAttributeView(PosixFileAttributeView.class),
        "The unreadable request fixture requires POSIX file permissions.");
    Path unreadableFile = temp.resolve("unreadable.json");
    String requestBody =
        """
        {
          "source": { "type": "NEW" },
          "steps": []
        }
        """;
    Files.writeString(unreadableFile, requestBody, StandardCharsets.UTF_8);
    Set<PosixFilePermission> originalPermissions = Files.getPosixFilePermissions(unreadableFile);
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    try (java.io.Closeable _ =
        () -> {
          Files.setPosixFilePermissions(unreadableFile, originalPermissions);
          Files.deleteIfExists(unreadableFile);
        }) {
      Files.setPosixFilePermissions(unreadableFile, Set.of());
      assertFalse(Files.isReadable(unreadableFile), "test setup must make the file unreadable");

      int exitCode =
          new GridGrindCli()
              .run(
                  new String[] {
                    "run",
                    "--request",
                    unreadableFile.toString(),
                    "--grant",
                    CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                  },
                  new ByteArrayInputStream(new byte[0]),
                  stdout,
                  stderr);

      CommandError failure = commandErrorOnStdout(stdout, stderr);

      assertEquals(1, exitCode);
      assertEquals(GridGrindProblemCode.IO_ERROR, failure.primaryProblem().code());
      assertEquals("run", failure.command());
      assertEquals(
          "Request file is not readable: " + unreadableFile.toAbsolutePath().normalize(),
          failure.primaryProblem().message());
    }
  }

  @Test
  void classifiesExecutionErrorsAndWritesFailureToResponsePath() throws IOException {
    Path responsePath =
        Files.createTempDirectory("gridgrind-execution-error-")
            .resolve("nested")
            .resolve("response.json");
    Files.createDirectories(responsePath.getParent());
    GridGrindCli cli =
        GridGrindCli.forTesting((request, bindings, sink) ->
            raiseInjectedFailure(new UnsupportedOperationException("boom")));

    int exitCode =
        cli.run(
            stdinExecutionArguments("--response", responsePath.toString()),
            new ByteArrayInputStream(
                requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                    .getBytes(StandardCharsets.UTF_8)),
            new ByteArrayOutputStream());

    WorkbookResult response = GridGrindJson.readWorkbookResult(Files.readAllBytes(responsePath));

    assertEquals(1, exitCode);
    assertInstanceOf(WorkbookResult.Failure.class, response);
    WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, failure.problem().code());
    assertEquals(GridGrindProblemCategory.INTERNAL, failure.problem().category());
    assertEquals("EXECUTE_REQUEST", failure.problem().context().type());
    assertEquals(java.util.Optional.of("NEW"), executeRequestContext(failure).sourceType());
    assertEquals(java.util.Optional.of("NONE"), executeRequestContext(failure).persistenceType());
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR.title(), failure.problem().message());
  }

  @Test
  void classifiesExecutionErrorsWithExistingSourceAndOverwritePersistence() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    GridGrindCli cli =
        GridGrindCli.forTesting((request, bindings, sink) ->
            raiseInjectedFailure(new UnsupportedOperationException("boom")));

    int exitCode =
        cli.run(
            stdinExecutionArguments(),
            new ByteArrayInputStream(
                requestJson(
                        "{ \"type\": \"EXISTING\", \"path\": \"/tmp/source.xlsx\" }",
                        """
                        {
                          "type": "OVERWRITE",
                          "security": {
                            "encryption": { "type": "NONE" },
                            "signature": { "type": "NONE" }
                          }
                        }
                        """,
                        "[]")
                    .getBytes(StandardCharsets.UTF_8)),
            stdout,
            stderr);

    WorkbookResult response = response(stdout, stderr);

    assertEquals(1, exitCode);
    assertInstanceOf(WorkbookResult.Failure.class, response);
    WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, failure.problem().code());
    assertEquals("EXECUTE_REQUEST", failure.problem().context().type());
    assertEquals(java.util.Optional.of("EXISTING"), executeRequestContext(failure).sourceType());
    assertEquals(
        java.util.Optional.of("OVERWRITE"), executeRequestContext(failure).persistenceType());
  }

  @Test
  void classifiesExecutionErrorsWithSaveAsPersistence() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    GridGrindCli cli =
        GridGrindCli.forTesting((request, bindings, sink) ->
            raiseInjectedFailure(new UnsupportedOperationException("boom")));

    int exitCode =
        cli.run(
            stdinExecutionArguments(),
            new ByteArrayInputStream(
                requestJson(
                        "{ \"type\": \"EXISTING\", \"path\": \"/tmp/source.xlsx\" }",
                        """
                        {
                          "type": "SAVE_AS",
                          "path": "/tmp/output.xlsx",
                          "ifExists": "REJECT",
                          "security": {
                            "encryption": { "type": "NONE" },
                            "signature": { "type": "NONE" }
                          }
                        }
                        """,
                        "[]")
                    .getBytes(StandardCharsets.UTF_8)),
            stdout,
            stderr);

    WorkbookResult response = response(stdout, stderr);

    assertEquals(1, exitCode);
    assertInstanceOf(WorkbookResult.Failure.class, response);
    WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
    assertEquals(GridGrindProblemCode.INTERNAL_ERROR, failure.problem().code());
    assertEquals("EXECUTE_REQUEST", failure.problem().context().type());
    assertEquals(java.util.Optional.of("EXISTING"), executeRequestContext(failure).sourceType());
    assertEquals(
        java.util.Optional.of("SAVE_AS"), executeRequestContext(failure).persistenceType());
  }

  @Test
  void redactsInternalExecutionErrorsWithoutMessages() throws IOException {
    Path responsePath = Path.of("gridgrind-cli-response-" + UUID.randomUUID() + ".json");
    GridGrindCli cli =
        GridGrindCli.forTesting(
            (request, bindings, sink) -> raiseInjectedFailure(new UnsupportedOperationException()));

    try (java.io.Closeable _ = () -> Files.deleteIfExists(responsePath)) {
      int exitCode =
          cli.run(
              stdinExecutionArguments("--response", responsePath.toString()),
              new ByteArrayInputStream(
                  requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                      .getBytes(StandardCharsets.UTF_8)),
              new ByteArrayOutputStream());

      WorkbookResult response = GridGrindJson.readWorkbookResult(Files.readAllBytes(responsePath));

      assertEquals(1, exitCode);
      assertInstanceOf(WorkbookResult.Failure.class, response);
      WorkbookResult.Failure failure = (WorkbookResult.Failure) response;
      assertEquals(GridGrindProblemCode.INTERNAL_ERROR, failure.problem().code());
      assertEquals("EXECUTE_REQUEST", failure.problem().context().type());
      assertEquals(GridGrindProblemCode.INTERNAL_ERROR.title(), failure.problem().message());
    }
  }

  @Test
  void returnsInvalidJsonForMalformedJson() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream("{".getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_JSON, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertTrue(requestIntakeContext(failure).byteOffset().isPresent());
    assertEquals(java.util.Optional.of(1), requestIntakeContext(failure).jsonLine());
    assertEquals(java.util.Optional.of(1), requestIntakeContext(failure).jsonColumn());
    assertEquals(java.util.Optional.empty(), requestIntakeContext(failure).jsonPath());
  }

  @Test
  void classifiesRequestShapeFailuresAsReadRequest() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream(
                    requestJson(
                            "{ \"type\": \"NEW\" }",
                            "{ \"type\": \"NONE\" }",
                            """
                            [
                              { "stepId": "summary", "target": { "type": "WORKBOOK_CURRENT" } }
                            ]
                            """)
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST_SHAPE, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(java.util.Optional.of("steps[0]"), requestIntakeContext(failure).jsonPath());
    assertFalse(failure.primaryProblem().message().contains("tools.jackson"));
    assertFalse(failure.primaryProblem().message().contains("dev.erst.gridgrind"));
  }

  @Test
  void classifiesMissingRequiredRootFieldsAsReadRequestShapeFailures() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream(
                    """
                    {
                      "source": { "type": "NEW" },
                      "persistence": { "type": "NONE" },
                      "execution": {
                        "mode": { "type": "FULL_XSSF" },
                        "journal": { "level": "SUMMARY" },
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
                    """
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST_SHAPE, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(Optional.of("protocolVersion"), requestIntakeContext(failure).jsonPath());
  }

  @Test
  void classifiesSemanticRequestValidationAsReadRequest() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream(
                    requestJson(
                            "{ \"type\": \"NEW\" }",
                            "{ \"type\": \"NONE\" }",
                            """
                            [
                              {
                                "stepId": "window",
                                "target": {
                                  "type": "RANGE_RECTANGULAR_WINDOW",
                                  "sheetName": "Budget",
                                  "topLeftAddress": "A1",
                                  "rowCount": 0,
                                  "columnCount": 1
                                },
                                "query": { "type": "GET_WINDOW" }
                              }
                            ]
                            """)
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(
        java.util.Optional.of("steps[0].target.rowCount"),
        requestIntakeContext(failure).jsonPath());
    assertEquals(java.util.Optional.empty(), requestIntakeContext(failure).jsonLine());
    assertEquals(java.util.Optional.empty(), requestIntakeContext(failure).jsonColumn());
  }

  @Test
  void rejectsOversizedRequestFilesBeforeExecution() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-request-too-large-", ".json");
    Files.writeString(
        requestPath,
        """
        {
          "source": { "type": "NEW" },
          "steps": [],
          "pad": "%s"
        }
        """
            .formatted("x".repeat((int) GridGrindJson.maxRequestDocumentBytes())),
        StandardCharsets.UTF_8);

    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(
        "Request JSON exceeds the maximum size of 16 MiB (16777216 bytes); move large authored"
            + " payloads into UTF8_FILE, FILE, or STANDARD_INPUT sources.",
        failure.primaryProblem().message());
  }

  @Test
  void writesResponsesToPathsWithoutParentDirectories() throws IOException {
    Path responsePath = Path.of("gridgrind-cli-" + UUID.randomUUID() + ".json");
    Path grantPath = CliGrantFixtureSupport.noPublication(List.of());

    try (java.io.Closeable _ = () -> Files.deleteIfExists(responsePath)) {
      int exitCode =
          new GridGrindCli()
              .run(
                  stdinExecutionArguments(
                      "--response", responsePath.toString(), "--grant", grantPath.toString()),
                  new ByteArrayInputStream(
                      requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                          .getBytes(StandardCharsets.UTF_8)),
                  new ByteArrayOutputStream());

      WorkbookResult response = GridGrindJson.readWorkbookResult(Files.readAllBytes(responsePath));

      assertEquals(0, exitCode);
      assertInstanceOf(WorkbookResult.Success.class, response);
    }
  }

  @Test
  void unknownCommandsKeepCommandErrorsOnStdoutWithoutWritingAResponsePath() throws IOException {
    Path responsePath = Files.createTempFile("gridgrind-parse-error-", ".json");
    Files.deleteIfExists(responsePath);
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                new String[] {"--bogus-flag", "--response", responsePath.toString()},
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    CommandError failure = commandError(stdout.toByteArray());

    assertEquals(2, exitCode);
    assertFalse(Files.exists(responsePath));
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals("cli", failure.command());
    assertEquals(
        "Unknown command: --bogus-flag. Use gridgrind help.", failure.primaryProblem().message());
  }

  @Test
  void reportsAResponseDirectoryAsAnArgumentProblemBeforeExecution(
      @org.junit.jupiter.api.io.TempDir Path responseDirectory) throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    GridGrindCli cli =
        GridGrindCli.forTesting((request, bindings, sink) ->
            raiseInjectedFailure(new UnsupportedOperationException("boom")));

    int exitCode =
        cli.run(
            stdinExecutionArguments("--response", responseDirectory.toString()),
            new ByteArrayInputStream(
                requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                    .getBytes(StandardCharsets.UTF_8)),
            stdout,
            stderr);

    assertEquals(2, exitCode);
    var problem = commandError(stdout.toByteArray()).primaryProblem();
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, problem.code());
    assertEquals(
        "Choose a new filename inside a writable directory for --response.", problem.resolution());
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
  }

  @Test
  void doesNotCloseProvidedStdinWhenReadingRequestFromStandardInput() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();

    try (TrackingInputStream stdin =
        new TrackingInputStream(
            requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                .getBytes(StandardCharsets.UTF_8))) {
      Path grantPath = CliGrantFixtureSupport.noPublication(List.of());
      int exitCode =
          new GridGrindCli()
              .run(stdinExecutionArguments("--grant", grantPath.toString()), stdin, stdout);

      assertEquals(0, exitCode);
      assertFalse(stdin.closed());
    }
  }

  @Test
  void rejectsSamePathForRequestAndResponse() throws IOException {
    Path path = Files.createTempFile("gridgrind-same-path-", ".json");

    try (java.io.Closeable _ = () -> Files.deleteIfExists(path)) {
      ByteArrayOutputStream stdout = new ByteArrayOutputStream();
      ByteArrayOutputStream stderr = new ByteArrayOutputStream();

      int exitCode =
          new GridGrindCli()
              .run(
                  new String[] {
                    "run",
                    "--request",
                    path.toString(),
                    "--response",
                    path.toString(),
                    "--grant",
                    CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                  },
                  new ByteArrayInputStream(new byte[0]),
                  stdout,
                  stderr);

      CommandError failure = commandErrorOnStdout(stdout, stderr);

      assertEquals(2, exitCode);
      assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
      assertEquals("run", failure.command());
      assertEquals(
          "--request and --response must not point to the same path",
          failure.primaryProblem().message());
    }
  }

  @Test
  void rejectsGetWindowWhenCellCountExceedsLimit() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream(
                    requestJson(
                            "{ \"type\": \"NEW\" }",
                            "{ \"type\": \"NONE\" }",
                            """
                            [
                              { "stepId": "ensure-sheet", "target": { "type": "SHEET_BY_NAME", "name": "S" }, "action": { "type": "ENSURE_SHEET" } },
                              {
                                "stepId": "w",
                                "target": {
                                  "type": "RANGE_RECTANGULAR_WINDOW",
                                  "sheetName": "S",
                                  "topLeftAddress": "A1",
                                  "rowCount": 1000,
                                  "columnCount": 1000
                                },
                                "query": { "type": "GET_WINDOW" }
                              }
                            ]
                            """)
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertTrue(
        failure.primaryProblem().message().contains("rowCount * columnCount must not exceed"),
        "message should state the limit");
  }
}
