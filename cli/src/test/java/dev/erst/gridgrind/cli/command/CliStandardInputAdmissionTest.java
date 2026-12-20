package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

/** Exercises the sole stdin channel through the real admitting command paths. */
class CliStandardInputAdmissionTest {
  private static final String REQUEST =
      """
      {"protocolVersion":2,"source":{"type":"NEW"},"persistence":{"type":"NONE"},"steps":[
        {"stepId":"ensure","target":{"type":"SHEET_BY_NAME","name":"Synthetic"},"action":{"type":"ENSURE_SHEET"}}
        %s
      ]}
      """;
  private static final String PAYLOAD_STEP =
      """
      ,{"stepId":"enter","target":{"type":"CELL_BY_ADDRESS","sheetName":"Synthetic","address":"A1"},
        "action":{"type":"SET_CELL","value":{"type":"TEXT","value":{"type":"STANDARD_INPUT"}}}}
      """;
  private static final String GRANT =
      """
      {"protocolVersion":2,"maxInputSnapshotBytes":1024,"readableResources":[{"type":"STANDARD_INPUT"}],
       "operationIds":["ENSURE_SHEET","SET_CELL","EXPECT_CELL_VALUE"],
       "targetAuthority":{"type":"WORKBOOK_WIDE"},"publicationAuthority":{"type":"NONE"},
       "allowedSecretReferences":[],"acceptancePolicy":%s}
      """;
  private static final String HOST_PAYLOAD =
      """
      {"type":"REQUIRE_ALL","requirements":[{"type":"TERMINAL_ASSERTIONS","assertions":[
        {"stepId":"host-check","target":{"type":"TABLE_CELL_BY_COLUMN_NAME","columnName":"Key",
         "row":{"type":"TABLE_ROW_BY_KEY_CELL","table":{"type":"TABLE_BY_NAME","name":"Synthetic"},
                "columnName":"Key","expectedValue":{"type":"TEXT","value":{"type":"STANDARD_INPUT"}}}},
         "assertion":{"type":"EXPECT_CELL_VALUE","expectedValue":{"type":"TEXT","value":"synthetic"}}}
      ]}]}
      """;

  @TempDir Path root;

  @ParameterizedTest
  @ValueSource(strings = {"run", "doctor"})
  void grantOnlyAndPlanOnlyRefuseBeforeQualifyingSecretsOrScratch(String command)
      throws IOException {
    assertConflict(command, REQUEST.formatted(""), HOST_PAYLOAD, "from-grant");
    assertConflict(
        command, REQUEST.formatted(PAYLOAD_STEP), "{\"type\":\"MINIMUM_ONLY\"}", "from-plan");
  }

  @ParameterizedTest
  @ValueSource(strings = {"run", "doctor"})
  void missingAuthorityDoesNotMaskPlanConflict(String command) throws IOException {
    assertIntakePrecedence(command, true, false);
  }

  @ParameterizedTest
  @ValueSource(strings = {"run", "doctor"})
  void existingResponseDoesNotMaskPlanConflict(String command) throws IOException {
    assertIntakePrecedence(command, true, true);
  }

  @ParameterizedTest
  @ValueSource(strings = {"run", "doctor"})
  void missingAuthorityMustBeReadWhenThePlanDoesNotKnowOfAConflict(String command)
      throws IOException {
    assertIntakePrecedence(command, false, false);
  }

  private void assertIntakePrecedence(
      String command, boolean planUsesStdin, boolean occupiedResponse) throws IOException {
    var scratch = root.resolve("unused-scratch");
    Files.createDirectories(scratch);
    var response = root.resolve("occupied.json");
    var args =
        new ArrayList<>(
            List.of(
                command,
                "--request",
                "-",
                "--execution-root",
                root.toString(),
                "--grant",
                root.resolve("missing.json").toString(),
                "--temp-root",
                scratch.toString()));
    if (occupiedResponse) {
      Files.writeString(response, "original response");
      args.addAll(List.of("--response", response.toString()));
    }
    var stdout = new ByteArrayOutputStream();
    var stderr = new ByteArrayOutputStream();
    String request = REQUEST.formatted(planUsesStdin ? PAYLOAD_STEP : "");
    int status =
        new GridGrindCli()
            .run(
                args.toArray(String[]::new),
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout,
                stderr);
    var problem =
        dev.erst.gridgrind.json.codec.GridGrindJsonMapperSupport.JSON_MAPPER
            .readTree(stdout.toByteArray())
            .path("problems")
            .path(0);
    if (planUsesStdin) {
      assertEquals("run".equals(command) && !occupiedResponse ? 2 : 1, status);
      assertEquals(
          "run".equals(command) ? "INVALID_ARGUMENTS" : "INVALID_REQUEST",
          problem.path("code").asString());
      assertTrue(problem.path("message").asString().contains("STANDARD_INPUT"));
    } else {
      assertEquals(1, status);
      assertEquals("IO_ERROR", problem.path("code").asString());
      assertEquals("READ_AUTHORITY", problem.path("context").path("type").asString());
    }
    if (occupiedResponse) {
      assertEquals("original response", Files.readString(response));
      assertTrue(stderr.size() > 0);
    }
    try (var retained = Files.list(scratch)) {
      assertTrue(retained.findAny().isEmpty());
    }
  }

  private void assertConflict(String command, String request, String policy, String label)
      throws IOException {
    var grant = Files.writeString(root.resolve(label + ".json"), GRANT.formatted(policy));
    var scratch = root.resolve(label + "-scratch");
    Files.createDirectories(scratch);
    var response = root.resolve(label + "-response.json");
    var stdout = new ByteArrayOutputStream();
    int exit =
        new GridGrindCli()
            .run(
                new String[] {
                  command,
                  "--request",
                  "-",
                  "--execution-root",
                  root.toString(),
                  "--grant",
                  grant.toString(),
                  "--secrets-provider",
                  root.resolve("missing-secrets").toString(),
                  "--temp-root",
                  scratch.toString(),
                  "--response",
                  response.toString()
                },
                new ByteArrayInputStream(request.getBytes(StandardCharsets.UTF_8)),
                stdout);
    assertEquals("run".equals(command) ? 2 : 1, exit);
    assertEquals(0, stdout.size());
    assertTrue(Files.readString(response).contains("STANDARD_INPUT-authored values require"));
    try (var retained = Files.list(scratch)) {
      assertTrue(retained.findAny().isEmpty());
    }
  }

  @ParameterizedTest
  @ValueSource(strings = {"run", "doctor"})
  void separateFileRequestLeavesStandardInputAvailableAndBorrowed(String command)
      throws IOException {
    var request = Files.writeString(root.resolve("request.json"), REQUEST.formatted(PAYLOAD_STEP));
    var grant =
        Files.writeString(
            root.resolve("grant.json"), GRANT.formatted("{\"type\":\"MINIMUM_ONLY\"}"));
    var stdout = new ByteArrayOutputStream();
    var args =
        new ArrayList<>(
            List.of(command, "--request", request.toString(), "--grant", grant.toString()));
    var payload =
        new ByteArrayInputStream("synthetic".getBytes(StandardCharsets.UTF_8)) {
          @Override
          public void close() {
            throw new AssertionError("CLI borrowed the process input");
          }
        };
    assertEquals(
        0,
        new GridGrindCli().run(args.toArray(String[]::new), payload, stdout),
        () -> stdout.toString(StandardCharsets.UTF_8));
    assertEquals(0, payload.available());
  }
}
