package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.json.codec.GridGrindJson;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Covers doctor diagnostics from an explicitly selected file provider. */
class CliSecretDiagnosticsTest {
  @TempDir Path root;

  @Test
  void doctorWarnsAboutAReferencedSecretFileWithoutReadingItImplicitly() throws IOException {
    Path provider = Files.createDirectory(root.resolve("secrets"));
    String synthetic = "test-secret-value";
    Files.writeString(provider.resolve("book-key"), synthetic + "\r\n");
    Path request =
        Files.writeString(
            root.resolve("request.json"),
            """
            {"protocolVersion":1,"source":{"type":"EXISTING","path":"book.xlsx",
              "security":{"passwordRef":{"id":"book-key"}}},
             "persistence":{"type":"NONE"},"steps":[]}
            """);

    byte[] implicit = doctor("doctor", "--request", request.toString());
    assertTrue(GridGrindJson.readRequestDoctorReport(implicit).warnings().isEmpty());

    byte[] explicit =
        doctor(
            "doctor", "--request", request.toString(), "--secrets-provider", provider.toString());
    var warnings = GridGrindJson.readRequestDoctorReport(explicit).warnings();
    assertTrue(
        warnings.stream()
            .anyMatch(warning ->
                warning.message().contains("book-key")
                    && warning.message().contains("ends with a line break")));
    assertFalse(new String(explicit, StandardCharsets.UTF_8).contains(synthetic));
  }

  private static byte[] doctor(String... args) throws IOException {
    var stdout = new ByteArrayOutputStream();
    int exit =
        new GridGrindCli()
            .run(args, InputStream.nullInputStream(), stdout, new ByteArrayOutputStream());
    assertEquals(0, exit);
    return stdout.toByteArray();
  }
}
