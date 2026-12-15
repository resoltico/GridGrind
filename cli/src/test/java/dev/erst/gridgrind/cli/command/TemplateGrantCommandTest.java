package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import dev.erst.gridgrind.json.codec.GridGrindJsonOutput;
import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Checks the request-derived grant draft and its output ownership. */
class TemplateGrantCommandTest {
  @TempDir Path root;

  @Test
  void refusesAResponseDraftWhenPublicationEscapesTheRequestRoot() throws Exception {
    Path request = escapingRequest();
    Path draft = root.resolve("grant-draft.json");
    var output = new ByteArrayOutputStream();
    int exit =
        new GridGrindCli()
            .run(
                new String[] {
                  "template", "grant", "--for", request.toString(), "--response", draft.toString()
                },
                InputStream.nullInputStream(),
                output,
                new ByteArrayOutputStream());
    assertFalse(Files.exists(draft));
    assertEquals(2, exit);
    String result = output.toString(StandardCharsets.UTF_8);
    assertTrue(result.contains("PATH_ESCAPES_ROOT"));
    assertTrue(result.contains("persistence.path"));
  }

  @Test
  void doctorReportsTheEscapingPublicationFieldWithOrWithoutAuthority() throws Exception {
    Path request = escapingRequest();
    Path grant =
        Files.write(
            root.resolve("denied-grant.json"),
            GridGrindJsonOutput.writeGrantBytes(ExecutionGrant.denied(), false));
    assertEscapingDoctorReport("doctor", "--request", request.toString());
    assertEscapingDoctorReport(
        "doctor", "--request", request.toString(), "--grant", grant.toString());
  }

  private Path escapingRequest() throws java.io.IOException {
    return Files.writeString(
        root.resolve("escaping.json"),
        """
        {"protocolVersion":1,"source":{"type":"NEW"},
         "persistence":{"type":"SAVE_AS","path":"../outside.xlsx","ifExists":"REPLACE"},
         "steps":[{"stepId":"e","target":{"type":"SHEET_BY_NAME","name":"Data"},
           "action":{"type":"ENSURE_SHEET"}}]}
        """);
  }

  private static void assertEscapingDoctorReport(String... args) throws java.io.IOException {
    var output = new ByteArrayOutputStream();
    int exit =
        new GridGrindCli()
            .run(args, InputStream.nullInputStream(), output, new ByteArrayOutputStream());
    assertEquals(1, exit);
    var report = GridGrindJson.readRequestDoctorReport(output.toByteArray());
    assertFalse(report.valid());
    assertEquals(
        dev.erst.gridgrind.core.problem.GridGrindProblemCode.PATH_ESCAPES_ROOT,
        report.problems().getFirst().code());
    assertTrue(output.toString(StandardCharsets.UTF_8).contains("persistence.path"));
  }

  @Test
  void derivesReviewableAuthorityForNestedFileInput() throws Exception {
    Files.writeString(root.resolve("payload.txt"), "Draft text");
    Path request = root.resolve("request.json");
    Files.writeString(
        request,
        """
        {"protocolVersion":1,"source":{"type":"NEW"},
         "persistence":{"type":"SAVE_AS","path":"out.xlsx","ifExists":"REPLACE"},
         "steps":[{"stepId":"write","target":{"type":"CELL_BY_ADDRESS",
          "sheetName":"Data","address":"A1"},"action":{"type":"SET_CELL",
          "value":{"type":"TEXT","value":{"type":"UTF8_FILE","path":"payload.txt"}}}}]}
        """);
    var output = new ByteArrayOutputStream();
    int exit =
        new GridGrindCli()
            .run(
                new String[] {"template", "grant", "--for", request.toString()},
                InputStream.nullInputStream(),
                output,
                new ByteArrayOutputStream());

    assertEquals(0, exit);
    ExecutionGrant grant = GridGrindJson.readGrant(output.toByteArray(), root);
    assertEquals(List.of("SET_CELL"), grant.operationIds());
    assertEquals(
        root.resolve("payload.txt"),
        assertInstanceOf(
                ExecutionGrant.ReadAuthority.File.class, grant.readableResources().getFirst())
            .path());
    assertEquals(1, grant.readableResources().size());
    assertEquals(1L << 20, grant.maxInputSnapshotBytes());
    assertEquals(
        root.resolve("out.xlsx"),
        assertInstanceOf(
                ExecutionGrant.PublicationAuthority.SaveAs.class, grant.publicationAuthority())
            .path());

    var doctorOutput = new ByteArrayOutputStream();
    int doctorExit =
        new GridGrindCli()
            .run(
                new String[] {"doctor", "--request", request.toString()},
                InputStream.nullInputStream(),
                doctorOutput,
                new ByteArrayOutputStream());
    assertEquals(0, doctorExit);
    var required =
        GridGrindJson.readRequestDoctorReport(doctorOutput.toByteArray())
            .requiredAuthority()
            .orElseThrow();
    assertEquals(List.of("payload.txt"), required.readablePaths());
    assertEquals(grant.operationIds(), required.operationIds());
  }

  @Test
  void refusesToOverwriteTheRequestWithItsDraft() {
    Path request = root.resolve("request.json");
    assertThrows(
        IllegalArgumentException.class,
        () ->
            CliArguments.parse(
                new String[] {
                  "template", "grant", "--for", request.toString(), "--response", request.toString()
                }));
  }

  @Test
  void malformedRequestProducesDeclaredCommandError() throws Exception {
    Path request = root.resolve("broken.json");
    Files.writeString(request, "{");
    var output = new ByteArrayOutputStream();
    int exit =
        new GridGrindCli()
            .run(
                new String[] {"template", "grant", "--for", request.toString()},
                InputStream.nullInputStream(),
                output,
                new ByteArrayOutputStream());
    assertEquals(2, exit);
    String result = output.toString(java.nio.charset.StandardCharsets.UTF_8);
    org.junit.jupiter.api.Assertions.assertTrue(result.contains("INVALID_JSON"));
    org.junit.jupiter.api.Assertions.assertFalse(result.contains("INTERNAL_ERROR"));
  }

  @Test
  void staticRefusalDoesNotProduceAGrantDraft() throws Exception {
    Path request = root.resolve("invalid-request.json");
    Files.writeString(
        request,
        """
        {"protocolVersion":1,"source":{"type":"NEW"},"persistence":{"type":"NONE"},
         "steps":[{"stepId":"e","target":{"type":"WORKBOOK_CURRENT"},
           "action":{"type":"ENSURE_SHEET"}}]}
        """);
    var output = new ByteArrayOutputStream();
    int exit =
        new GridGrindCli()
            .run(
                new String[] {"template", "grant", "--for", request.toString()},
                InputStream.nullInputStream(),
                output,
                new ByteArrayOutputStream());
    assertEquals(2, exit);
    org.junit.jupiter.api.Assertions.assertTrue(
        output.toString(java.nio.charset.StandardCharsets.UTF_8).contains("INVALID_REQUEST"));
  }
}
