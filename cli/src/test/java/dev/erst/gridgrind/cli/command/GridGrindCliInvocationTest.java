package dev.erst.gridgrind.cli.command;

import static dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.result.CommandError;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.core.result.WorkbookResults;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Optional;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;

/** Focused invocation-path tests for stdin discovery and execution behavior. */
class GridGrindCliInvocationTest extends GridGrindCliTestSupport {
  @Test
  void noArgInvocationDisplaysHelp() throws IOException {
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int exit = successfulCli().run(new String[0], InputStream.nullInputStream(), stdout, stderr);
    assertEquals(0, exit);
    assertTrue(stdout.toString(StandardCharsets.UTF_8).contains("Usage:"));
    assertTrue(stderr.toString(StandardCharsets.UTF_8).isEmpty());
  }

  @Test
  void missingRequiredRequestWritesCommandErrorToStdout(@TempDir Path temp) throws IOException {
    Path responsePath = temp.resolve("out.json");
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        successfulCli()
            .run(
                new String[] {"run", "--response", responsePath.toString()},
                new ByteArrayInputStream(new byte[0]),
                stdout,
                stderr);

    assertEquals(2, exitCode);
    assertFalse(Files.exists(responsePath));
    CommandError failure = commandErrorOnStdout(stdout, stderr);
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals(java.util.Optional.of("--request"), parseArgumentsContext(failure).argumentName());
  }

  @Test
  void unknownOptionWritesAnArgumentRefusalToTheResponseFile(@TempDir Path temp)
      throws IOException {
    Path response = temp.resolve("out.json");
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int exit =
        successfulCli()
            .run(
                new String[] {"version", "--bogus", "--response", response.toString()},
                InputStream.nullInputStream(),
                stdout,
                stderr);
    assertEquals(2, exit);
    assertEquals(0, stdout.size());
    assertEquals(0, stderr.size());
    CommandError failure = commandError(Files.readAllBytes(response));
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.primaryProblem().code());
    assertEquals(Optional.of("--bogus"), parseArgumentsContext(failure).argumentName());
  }

  @Test
  void missingRequestBeforeGrantWritesTheRefusalToStdout(@TempDir Path temp) throws IOException {
    Path response = temp.resolve("out.json");
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int exit =
        successfulCli()
            .run(
                new String[] {
                  "run", "--request", "--grant", "g.json", "--response", response.toString()
                },
                InputStream.nullInputStream(),
                stdout,
                stderr);
    assertEquals(2, exit);
    assertFalse(Files.exists(response));
    var problem = commandErrorOnStdout(stdout, stderr).primaryProblem();
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, problem.code());
    assertEquals("Missing value for --request", problem.message());
  }

  @Test
  void doctorRejectsAnInvalidProviderBeforeRequestIntake(@TempDir Path temp) throws IOException {
    Path provider = Files.writeString(temp.resolve("provider.txt"), "not a directory");
    Path response = Files.writeString(temp.resolve("result.xlsx"), "workbook sentinel");
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    try (var stdin =
        new InputStream() {
          @Override
          public int read() {
            throw new AssertionError("A precheck must not read the request");
          }

          @Override
          public int read(byte[] bytes, int offset, int length) {
            return read();
          }
        }) {
      assertEquals(
          2,
          successfulCli()
              .run(
                  new String[] {
                    "doctor",
                    "--request",
                    "-",
                    "--execution-root",
                    temp.toString(),
                    "--secrets-provider",
                    provider.toString(),
                    "--response",
                    response.toString()
                  },
                  stdin,
                  stdout,
                  stderr));
    }
    var failure = commandErrorOnStdout(stdout, stderr).primaryProblem();
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, failure.code());
    assertEquals("--secrets-provider must name a directory", failure.message());
    assertEquals("workbook sentinel", Files.readString(response));
  }

  @Test
  void requestCommandsKeepMissingRequestRefusalsOnStdout(@TempDir Path temp) throws IOException {
    assertEarlyRequestRefusals(temp, 1, "IO_ERROR");
  }

  @ParameterizedTest
  @CsvSource({"'{',INVALID_JSON", "'{}',INVALID_REQUEST_SHAPE"})
  void requestCommandsKeepUndecodedRefusalsOnStdout(
      String input, String problem, @TempDir Path temp) throws IOException {
    Files.writeString(temp.resolve("request.json"), input);
    assertEarlyRequestRefusals(temp, 2, problem);
  }

  private static void assertEarlyRequestRefusals(Path temp, int runExit, String problem)
      throws IOException {
    var cli = successfulCli();
    String request = temp.resolve("request.json").toString();
    Path response = temp.resolve("response.json");
    assertEarlyRequestRefusal(
        cli, response, runExit, problem, "run", "--request", request, "--grant", "not-read.json");
    assertEarlyRequestRefusal(cli, response, 1, problem, "doctor", "--request", request);
    assertEarlyRequestRefusal(
        cli, response, runExit, problem, "template", "grant", "--for", request);
  }

  private static void assertEarlyRequestRefusal(
      GridGrindCli cli, Path response, int exit, String problem, String... command)
      throws IOException {
    var args = new java.util.ArrayList<>(List.of(command));
    args.addAll(List.of("--response", response.toString()));
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    assertEquals(
        exit,
        cli.run(args.toArray(String[]::new), InputStream.nullInputStream(), stdout, stderr),
        args::toString);
    assertTrue(
        stdout.toString(StandardCharsets.UTF_8).contains("\"code\":\"" + problem + "\""),
        args::toString);
    assertEquals(0, stderr.size(), args::toString);
    assertFalse(Files.exists(response), args::toString);
  }

  @Test
  void malformedAssignedResponseWritesTheRefusalToStdout(@TempDir Path temp) throws IOException {
    Path response = temp.resolve("out.json");
    Path malformed = temp.resolve("bad.json");
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int exit =
        successfulCli()
            .run(
                new String[] {
                  "version", "--response", response.toString(), "--response=" + malformed
                },
                InputStream.nullInputStream(),
                stdout,
                stderr);
    assertEquals(2, exit);
    var problem = commandErrorOnStdout(stdout, stderr).primaryProblem();
    assertEquals(GridGrindProblemCode.INVALID_ARGUMENTS, problem.code());
    assertEquals(
        "Use a space between the option and its value: --response <value>", problem.message());
    assertFalse(Files.exists(response));
    assertFalse(Files.exists(malformed));
  }

  @Test
  void responseCannotOccupyAMissingInputOrAuthorizedWorkbook(@TempDir Path temp)
      throws IOException {
    Path shared = temp.resolve("result.xlsx");
    Path request =
        Files.writeString(
            temp.resolve("request.json"),
            requestJson(
                "{ \"type\": \"NEW\" }",
                "{ \"type\": \"SAVE_AS\", \"path\": \"result.xlsx\", \"ifExists\": \"REJECT\" }",
                """
                [{"stepId":"sheet","target":{"type":"SHEET_BY_NAME","name":"S"},"action":{"type":"ENSURE_SHEET"}}]
                """));
    Path grant =
        CliGrantFixtureSupport.saveAs(
            List.of("ENSURE_SHEET"),
            List.of(),
            shared,
            dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookPersistence.IfExists.REJECT);
    var cli = new GridGrindCli();
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    for (String[] args :
        List.of(
            new String[] {
              "run",
              "--request",
              request.toString(),
              "--grant",
              shared.toString(),
              "--response",
              shared.toString()
            },
            new String[] {
              "doctor",
              "--request",
              request.toString(),
              "--secrets-provider",
              shared.toString(),
              "--response",
              shared.toString()
            },
            new String[] {
              "template",
              "grant",
              "--bogus",
              "--for",
              shared.toString(),
              "--response",
              shared.toString()
            },
            new String[] {
              "run",
              "--request",
              request.toString(),
              "--grant",
              grant.toString(),
              "--response",
              shared.toString()
            },
            new String[] {
              "doctor", "--request", request.toString(), "--response", shared.toString()
            })) {
      stdout.reset();
      stderr.reset();
      assertEquals(2, cli.run(args, InputStream.nullInputStream(), stdout, stderr));
      assertEquals(
          GridGrindProblemCode.INVALID_ARGUMENTS,
          commandErrorOnStdout(stdout, stderr).primaryProblem().code());
      assertFalse(Files.exists(shared));
    }
  }

  @org.junit.jupiter.params.ParameterizedTest
  @org.junit.jupiter.params.provider.CsvSource({
    "run, 2, file, save, book.xlsx", "doctor, 1, file, save, book.xlsx",
    "run, 2, stdin, save, book.xlsx", "doctor, 1, stdin, save, book.xlsx",
    "run, 2, file, source, book.xlsx", "doctor, 1, file, source, book.xlsx",
    "run, 2, stdin, source, book.xlsx", "doctor, 1, stdin, source, book.xlsx",
    "run, 2, file, input, content.txt", "doctor, 1, file, input, content.txt",
    "run, 2, stdin, input, content.txt", "doctor, 1, stdin, input, content.txt"
  })
  void responseProtectsIndependentlyBoundPaths(
      String command,
      int distinctExit,
      String transport,
      String role,
      String destination,
      @TempDir Path temp)
      throws IOException {
    String document = partialRequest(role);
    Path request = Files.writeString(temp.resolve("request.json"), document);
    List<String> args = partialRequestArguments(command, transport, request);
    var cli = new GridGrindCli();
    Path distinct = temp.resolve("distinct.json");
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    assertEquals(distinctExit, invokeWithResponse(cli, args, document, distinct, stdout, stderr));
    assertEquals(0, stdout.size());
    assertEquals(0, stderr.size());
    assertTrue(Files.readString(distinct).contains("INVALID_REQUEST_SHAPE"));

    Path colliding = temp.resolve(destination);
    assertCollision(cli, args, document, colliding, stdout, stderr);
    assertFalse(Files.exists(colliding));
    Files.writeString(colliding, "original content");
    assertCollision(cli, args, document, colliding, stdout, stderr);
    assertEquals("original content", Files.readString(colliding));
  }

  private static String partialRequest(String role) {
    String source =
        "source".equals(role)
            ? """
            {"type":"EXISTING","path":"book.xlsx"}
            """
            : """
            {"type":"NEW"}
            """;
    String persistence =
        "save".equals(role)
            ? """
            {"type":"SAVE_AS","path":"book.xlsx","ifExists":"REJECT"}
            """
            : """
            {"type":"NONE"}
            """;
    String validStep =
        "input".equals(role)
            ? """
            {"stepId":"text","target":{"type":"CELL_BY_ADDRESS","sheetName":"S","address":"A1"},
             "action":{"type":"SET_CELL","value":{"type":"TEXT","value":{"type":"UTF8_FILE","path":"content.txt"}}}},
            """
            : "";
    return requestJson(
        source,
        persistence,
        "["
            + validStep
            + """
            {"stepId":"invalid","target":{"type":"WORKBOOK_CURRENT"},"action":{"type":"UNKNOWN_ACTION"}}
            ]
            """);
  }

  private static List<String> partialRequestArguments(String command, String transport, Path file)
      throws IOException {
    Path grant = CliGrantFixtureSupport.noPublication(List.of());
    if ("stdin".equals(transport)) {
      return List.of(
          command,
          "--request",
          "-",
          "--execution-root",
          file.getParent().toString(),
          "--grant",
          grant.toString());
    }
    return List.of(command, "--request", file.toString(), "--grant", grant.toString());
  }

  private static void assertCollision(
      GridGrindCli cli,
      List<String> args,
      String document,
      Path response,
      ByteArrayOutputStream stdout,
      ByteArrayOutputStream stderr)
      throws IOException {
    assertEquals(2, invokeWithResponse(cli, args, document, response, stdout, stderr));
    assertEquals(
        GridGrindProblemCode.INVALID_ARGUMENTS,
        commandErrorOnStdout(stdout, stderr).primaryProblem().code());
  }

  private static int invokeWithResponse(
      GridGrindCli cli,
      List<String> args,
      String document,
      Path response,
      ByteArrayOutputStream stdout,
      ByteArrayOutputStream stderr)
      throws IOException {
    List<String> invocation = new java.util.ArrayList<>(args);
    invocation.addAll(List.of("--response", response.toString()));
    stdout.reset();
    stderr.reset();
    return cli.run(
        invocation.toArray(String[]::new),
        new ByteArrayInputStream(document.getBytes(StandardCharsets.UTF_8)),
        stdout,
        stderr);
  }

  @Test
  void explicitStdinExecutionRequiresItsRootBeforeReading() throws IOException {
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    int exit =
        successfulCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "-",
                  "--grant",
                  CliGrantFixtureSupport.noPublication(List.of()).toString()
                },
                InputStream.nullInputStream(),
                stdout,
                stderr);
    var failure = commandErrorOnStdout(stdout, stderr);
    assertEquals(2, exit);
    assertEquals(Optional.of("--execution-root"), parseArgumentsContext(failure).argumentName());
  }

  @Test
  void noArgInvocationExecutesWhenStandardInputContainsARequestAndExecutionRootIsExplicit()
      throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    Path workspace = Files.createTempDirectory("gridgrind-no-arg-root-");

    int exitCode =
        successfulCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  "-",
                  "--execution-root",
                  workspace.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                new ByteArrayInputStream(
                    requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"NONE\" }", "[]")
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    assertEquals(0, exitCode);
    assertEquals("", stderr.toString(StandardCharsets.UTF_8));
    assertInstanceOf(
        WorkbookResult.Success.class, GridGrindJson.readWorkbookResult(stdout.toByteArray()));
  }

  @Test
  void invocationPinsNonStringSubtypeDiscriminatorsToTheExactTypeField() throws IOException {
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
                                "stepId": "bad-shape",
                                "target": { "type": "WORKBOOK_CURRENT" },
                                "query": { "type": 1 }
                              }
                            ]
                            """)
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST_SHAPE, failure.primaryProblem().code());
    assertEquals("run", failure.command());
    assertEquals(
        java.util.Optional.of("steps[0].query.type"), requestIntakeContext(failure).jsonPath());
    assertEquals(
        "Field 'steps[0].query.type' must be a JSON string type id",
        failure.primaryProblem().message());
    assertEquals(
        "Replace field 'steps[0].query.type' with a JSON string type id.",
        failure.primaryProblem().resolution());
  }

  @Test
  void invocationQualifiesStepTargetMissingTypeMessagesToTheExactNestedPath() throws IOException {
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
                                "stepId": "bad-target",
                                "target": {},
                                "query": { "type": "GET_WORKBOOK_SUMMARY" }
                              }
                            ]
                            """)
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST_SHAPE, failure.primaryProblem().code());
    assertEquals(Optional.of("steps[0].target.type"), requestIntakeContext(failure).jsonPath());
    assertEquals(
        "Missing required field 'steps[0].target.type'", failure.primaryProblem().message());
    assertTrue(failure.primaryProblem().resolution().contains("steps[0].target.type"));
  }

  @Test
  void executeAndDoctorRequestShareTheSameProblemCoreForMalformedRequests() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-malformed-request-", ".json");
    Files.writeString(
        requestPath,
        minimalRequestJson(
            "{ \"type\": \"NEW\" }",
            "{ \"type\": \"NONE\" }",
            """
            [
              {
                "stepId": "bad-target",
                "target": {},
                "query": { "type": "GET_WORKBOOK_SUMMARY" }
              }
            ]
            """));
    ByteArrayOutputStream executeStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream executeStderr = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStderr = new ByteArrayOutputStream();

    int executeExitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                InputStream.nullInputStream(),
                executeStdout,
                executeStderr);
    int doctorExitCode =
        new GridGrindCli()
            .run(
                new String[] {"doctor", "--request", requestPath.toString()},
                InputStream.nullInputStream(),
                doctorStdout,
                doctorStderr);

    CommandError executeDiagnostic = commandErrorOnStdout(executeStdout, executeStderr);
    RequestDoctorReport doctorReport = doctorReport(doctorStdout, doctorStderr);

    assertEquals(2, executeExitCode);
    assertEquals(1, doctorExitCode);
    assertEquals(executeDiagnostic.primaryProblem(), doctorReport.primaryProblem().orElseThrow());
    assertEquals(
        Optional.of("steps[0].target.type"), requestIntakeContext(executeDiagnostic).jsonPath());
    assertEquals(
        Optional.of("steps[0].target.type"), requestIntakeContext(doctorReport).jsonPath());
  }

  @Test
  void executeRejectsStaticSemanticFailuresBeforeExecutionAndMatchesDoctor() throws IOException {
    GridGrindCli cli =
        GridGrindCli.forTesting((request, inputs, sink) ->
            raiseInjectedFailure(
                new AssertionError("static-invalid request must not reach execution")));
    byte[] request =
        requestJson("{ \"type\": \"NEW\" }", "{ \"type\": \"OVERWRITE\" }", "[]")
            .getBytes(StandardCharsets.UTF_8);
    ByteArrayOutputStream executeStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream executeStderr = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStderr = new ByteArrayOutputStream();
    Path workspace = Files.createTempDirectory("gridgrind-static-validation-root-");

    int executeExitCode =
        cli.run(
            stdinExecutionArguments(),
            new ByteArrayInputStream(request),
            executeStdout,
            executeStderr);
    int doctorExitCode =
        cli.run(
            new String[] {"doctor", "--request", "-", "--execution-root", workspace.toString()},
            new ByteArrayInputStream(request),
            doctorStdout,
            doctorStderr);

    CommandError executeDiagnostic = commandErrorOnStdout(executeStdout, executeStderr);
    RequestDoctorReport doctorReport = doctorReport(doctorStdout, doctorStderr);

    assertEquals(2, executeExitCode);
    assertEquals(1, doctorExitCode);
    assertEquals(doctorReport.problems(), executeDiagnostic.problems());
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, executeDiagnostic.primaryProblem().code());
    assertInstanceOf(
        ProblemContext.ValidateRequest.class, executeDiagnostic.primaryProblem().context());
  }

  @Test
  void executeReportsKnownButIncompatibleTargetsAsStaticProblemsInsteadOfInternalErrors()
      throws IOException {
    GridGrindCli cli =
        GridGrindCli.forTesting((request, inputs, sink) ->
            raiseInjectedFailure(
                new AssertionError("static-invalid request must not reach execution")));
    byte[] request =
        requestJson(
                "{ \"type\": \"NEW\" }",
                "{ \"type\": \"NONE\" }",
                """
                [
                  {
                    "stepId": "set-cell",
                    "target": { "type": "WORKBOOK_CURRENT" },
                    "action": {
                      "type": "SET_CELL",
                      "value": { "type": "NUMBER", "value": 1.0 }
                    }
                  },
                  {
                    "stepId": "ensure-sheet",
                    "target": { "type": "WORKBOOK_CURRENT" },
                    "action": { "type": "ENSURE_SHEET" }
                  }
                ]
                """)
            .getBytes(StandardCharsets.UTF_8);
    ByteArrayOutputStream executeStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream executeStderr = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStderr = new ByteArrayOutputStream();
    Path workspace = Files.createTempDirectory("gridgrind-incompatible-target-root-");

    int executeExitCode =
        cli.run(
            stdinExecutionArguments(),
            new ByteArrayInputStream(request),
            executeStdout,
            executeStderr);
    int doctorExitCode =
        cli.run(
            new String[] {"doctor", "--request", "-", "--execution-root", workspace.toString()},
            new ByteArrayInputStream(request),
            doctorStdout,
            doctorStderr);

    CommandError executeDiagnostic = commandErrorOnStdout(executeStdout, executeStderr);
    RequestDoctorReport doctorReport = doctorReport(doctorStdout, doctorStderr);

    assertEquals(2, executeExitCode);
    assertEquals(1, doctorExitCode);
    assertEquals(doctorReport.problems(), executeDiagnostic.problems());
    assertEquals(
        List.of(GridGrindProblemCode.INVALID_REQUEST, GridGrindProblemCode.INVALID_REQUEST),
        executeDiagnostic.problems().stream().map(problem -> problem.code()).toList());
    List<ProblemContext.ValidateRequest> contexts =
        executeDiagnostic.problems().stream()
            .map(problem ->
                assertInstanceOf(ProblemContext.ValidateRequest.class, problem.context()))
            .toList();
    assertEquals(
        List.of(Optional.of("steps[0].target.type"), Optional.of("steps[1].target.type")),
        contexts.stream().map(context -> context.json().orElseThrow().jsonPathValue()).toList());
  }

  @Test
  void executeAndDoctorPreserveEveryOrderedStructuralProblemAndItsLocation() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-multi-fault-request-", ".json");
    Files.writeString(
        requestPath,
        """
        {
          "protocolVersion": 2,
          "planId": 7,
          "source": { "type": "NEW", "unexpected": true },
          "persistence": null,
          "steps": [],
          "planId": null
        }
        """);
    ByteArrayOutputStream executeStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream executeStderr = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStderr = new ByteArrayOutputStream();

    int executeExitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                InputStream.nullInputStream(),
                executeStdout,
                executeStderr);
    int doctorExitCode =
        new GridGrindCli()
            .run(
                new String[] {"doctor", "--request", requestPath.toString()},
                InputStream.nullInputStream(),
                doctorStdout,
                doctorStderr);

    CommandError executeDiagnostic = commandErrorOnStdout(executeStdout, executeStderr);
    RequestDoctorReport doctorReport = doctorReport(doctorStdout, doctorStderr);

    assertEquals(2, executeExitCode);
    assertEquals(1, doctorExitCode);
    assertEquals(doctorReport.problems(), executeDiagnostic.problems());
    assertEquals(5, executeDiagnostic.problems().size());
    assertEquals(
        List.of(
            GridGrindProblemCode.INVALID_REQUEST_SHAPE,
            GridGrindProblemCode.INVALID_REQUEST_SHAPE,
            GridGrindProblemCode.INVALID_REQUEST_SHAPE,
            GridGrindProblemCode.INVALID_JSON,
            GridGrindProblemCode.INVALID_REQUEST_SHAPE),
        executeDiagnostic.problems().stream().map(problem -> problem.code()).toList());

    List<ProblemContext.ReadRequest> contexts =
        executeDiagnostic.problems().stream()
            .map(problem -> assertInstanceOf(ProblemContext.ReadRequest.class, problem.context()))
            .toList();
    assertEquals(Optional.of("planId"), contexts.get(0).jsonPath());
    assertTrue(contexts.get(0).byteOffset().isPresent());
    assertEquals(Optional.of("source.unexpected"), contexts.get(1).jsonPath());
    assertEquals(Optional.of("persistence"), contexts.get(2).jsonPath());
    JsonLocation.DuplicateKey duplicate = contexts.get(3).duplicateKey().orElseThrow();
    assertEquals("", duplicate.containingObjectPath());
    assertEquals("planId", duplicate.key());
    assertEquals(0, duplicate.occurrenceOrdinal());
    assertTrue(duplicate.byteOffset() > contexts.get(2).byteOffset().orElseThrow());
    assertEquals(Optional.of("planId"), contexts.get(4).jsonPath());
    assertEquals(duplicate.byteOffset(), contexts.get(4).byteOffset().orElseThrow());
  }

  @Test
  void executeAndDoctorOrderStructuralIntakeBeforeAnEarlierBindingFailure() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-phase-ordered-request-", ".json");
    Files.writeString(
        requestPath,
        """
        {
          "protocolVersion": 2,
          "source": { "type": "EXISTING", "path": "input.xls" },
          "persistence": { "type": "NONE" },
          "unexpected": true,
          "steps": []
        }
        """);
    ByteArrayOutputStream executeStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream executeStderr = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStdout = new ByteArrayOutputStream();
    ByteArrayOutputStream doctorStderr = new ByteArrayOutputStream();

    int executeExitCode =
        new GridGrindCli()
            .run(
                new String[] {
                  "run",
                  "--request",
                  requestPath.toString(),
                  "--grant",
                  CliGrantFixtureSupport.noPublication(java.util.List.of()).toString()
                },
                InputStream.nullInputStream(),
                executeStdout,
                executeStderr);
    int doctorExitCode =
        new GridGrindCli()
            .run(
                new String[] {"doctor", "--request", requestPath.toString()},
                InputStream.nullInputStream(),
                doctorStdout,
                doctorStderr);

    CommandError executeDiagnostic = commandErrorOnStdout(executeStdout, executeStderr);
    RequestDoctorReport doctorReport = doctorReport(doctorStdout, doctorStderr);

    assertEquals(2, executeExitCode);
    assertEquals(1, doctorExitCode);
    assertEquals(doctorReport.problems(), executeDiagnostic.problems());
    assertEquals(2, executeDiagnostic.problems().size());

    ProblemContext.ReadRequest structural =
        assertInstanceOf(
            ProblemContext.ReadRequest.class, executeDiagnostic.problems().get(0).context());
    ProblemContext.BindRequest binding =
        assertInstanceOf(
            ProblemContext.BindRequest.class, executeDiagnostic.problems().get(1).context());
    assertEquals(Optional.of("unexpected"), structural.jsonPath());
    assertEquals(Optional.of("source.path"), binding.jsonPath());
    assertTrue(
        structural.byteOffset().orElseThrow() > binding.byteOffset().orElseThrow(),
        "phase order must outrank source position");
  }

  @Test
  void invocationNamesTheOwnedTargetTypeFieldForCustomTargetShapeFailures() throws IOException {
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
                                "stepId": "bad-target",
                                "target": { "type": 7 },
                                "query": { "type": "GET_WORKBOOK_SUMMARY" }
                              }
                            ]
                            """)
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST_SHAPE, failure.primaryProblem().code());
    assertEquals(Optional.of("steps[0].target.type"), requestIntakeContext(failure).jsonPath());
    assertEquals(
        "Field 'steps[0].target.type' must be a JSON string type id",
        failure.primaryProblem().message());
    assertTrue(failure.primaryProblem().resolution().contains("steps[0].target.type"));
  }

  @Test
  void invocationPinsNonXlsxPathViolationsToTheExactPathField() throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();

    int exitCode =
        new GridGrindCli()
            .run(
                stdinExecutionArguments(),
                new ByteArrayInputStream(
                    requestJson(
                            "{ \"type\": \"NEW\" }",
                            "{ \"type\": \"SAVE_AS\", \"path\": \"budget.txt\", \"ifExists\":"
                                + " \"REJECT\" }",
                            "[]")
                        .getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);

    CommandError failure = commandErrorOnStdout(stdout, stderr);

    assertEquals(2, exitCode);
    assertEquals(GridGrindProblemCode.INVALID_REQUEST, failure.primaryProblem().code());
    assertEquals(Optional.of("persistence.path"), requestIntakeContext(failure).jsonPath());
    assertEquals("path must end in .xlsx (got: '.txt')", failure.primaryProblem().message());
    assertTrue(failure.primaryProblem().resolution().contains("persistence.path"));
  }

  @Test
  void noArgInvocationWithInteractiveStandardInputReturnsCommandErrorWithoutReadingInput()
      throws IOException {
    ByteArrayOutputStream stdout = new ByteArrayOutputStream();
    ByteArrayOutputStream stderr = new ByteArrayOutputStream();
    try (InputStream blockingStdin =
        new InputStream() {
          @Override
          public int read() throws IOException {
            throw new AssertionError("interactive no-arg execution must not read stdin");
          }

          @Override
          public int read(byte[] b, int off, int len) throws IOException {
            throw new AssertionError("interactive no-arg execution must not read stdin");
          }
        }) {
      int exitCode = helpOnlyCli().run(new String[0], blockingStdin, stdout, stderr);

      assertEquals(0, exitCode);
      assertTrue(stdout.toString(StandardCharsets.UTF_8).contains("Usage:"));
      assertTrue(stderr.toString(StandardCharsets.UTF_8).isEmpty());
    }
  }

  private static GridGrindCli successfulCli() {
    return GridGrindCli.forTesting((ignoredRequest, ignoredBindings, ignoredSink) ->
        WorkbookResults.success(List.of(), List.of(), List.of()));
  }

  private static GridGrindCli helpOnlyCli() {
    return GridGrindCli.forTesting((ignoredRequest, ignoredBindings, ignoredSink) -> {
      throw new AssertionError("interactive no-arg invocation must not execute a request");
    });
  }
}
