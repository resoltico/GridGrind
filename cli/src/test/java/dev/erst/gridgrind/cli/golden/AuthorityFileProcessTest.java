package dev.erst.gridgrind.cli.golden;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.json.codec.GridGrindJsonOutput;
import java.io.IOException;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import org.junit.jupiter.api.Assumptions;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

/** Bounds authority path qualification in the packaged process, including a FIFO with no writer. */
class AuthorityFileProcessTest {
  @TempDir Path root;

  @ParameterizedTest
  @ValueSource(strings = {"run", "doctor"})
  void rejectsFifoBeforeOpeningHostExecutionResourcesAndAcceptsARegularSymlink(String command)
      throws IOException, InterruptedException {
    Assumptions.assumeTrue(
        FileSystems.getDefault().supportedFileAttributeViews().contains("posix"));
    Path request =
        Files.writeString(
            root.resolve("request.json"),
            """
            {"protocolVersion":2,"source":{"type":"NEW"},"persistence":{"type":"NONE"},"steps":[]}
            """);
    Path fifo = root.resolve("authority.fifo");
    assertEquals(0, GoldenLauncher.runProcess(List.of("mkfifo", fifo.toString()), root, 5).exit());
    Path scratch = root.resolve("unused-scratch");
    Files.createDirectories(scratch);
    var refusal =
        run(
            command,
            request,
            fifo,
            List.of(
                "--temp-root",
                scratch.toString(),
                "--secrets-provider",
                root.resolve("missing-provider").toString()));
    assertEquals(1, refusal.exit(), refusal.stdout());
    var problem = GoldenSnapshots.JSON.readTree(refusal.stdout()).path("problems").path(0);
    assertEquals("IO_ERROR", problem.path("code").asString());
    assertEquals("READ_AUTHORITY", problem.path("context").path("type").asString());
    assertEquals(fifo.toString(), problem.path("context").path("authorityPath").asString());
    assertEquals(
        "Could not read the selected authority document.", problem.path("message").asString());
    assertFalse(Files.readString(root.resolve("classes.log")).contains("NativeProviderLoader"));
    assertTrue(Files.isDirectory(scratch));

    Path grant =
        Files.write(
            root.resolve("grant.json"),
            GridGrindJsonOutput.writeGrantBytes(ExecutionGrant.denied(), false));
    assertEquals(0, run(command, request, grant, List.of()).exit());
    Path link = Files.createSymbolicLink(root.resolve("grant-link.json"), grant.getFileName());
    assertEquals(0, run(command, request, link, List.of()).exit());
  }

  private GoldenLauncher.Result run(String command, Path request, Path grant, List<String> options)
      throws IOException, InterruptedException {
    var args =
        new ArrayList<>(
            List.of(
                Path.of(System.getProperty("java.home"), "bin", "java").toString(),
                "--illegal-native-access=deny",
                "--illegal-final-field-mutation=deny",
                "-Xlog:class+load=info:file=" + root.resolve("classes.log"),
                "-jar",
                GoldenLauncher.REPOSITORY
                    .resolve("cli/build/jars/shadowJar/gridgrind.jar")
                    .toString(),
                command,
                "--request",
                request.toString(),
                "--grant",
                grant.toString()));
    args.addAll(options);
    return GoldenLauncher.runProcess(args, root, 15);
  }
}
