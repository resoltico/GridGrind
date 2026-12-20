package dev.erst.gridgrind.cli.golden;

import static org.junit.jupiter.api.Assertions.fail;

import dev.erst.gridgrind.cli.command.GridGrindCli;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.TimeUnit;

/** Exercises the public transport both inside the JVM and through the delivered artifact. */
enum GoldenLauncher implements WorkbookLauncher {
  IN_PROCESS,
  SHADOW_JAR;

  static final Path REPOSITORY = Path.of(System.getProperty("gridgrind.repository"));
  private static final int TIMEOUT_OUTPUT_BYTES = 16 * 1024;

  @Override
  public Result run(Path workspace, String... arguments) throws IOException, InterruptedException {
    if (this == IN_PROCESS) {
      ByteArrayOutputStream stdout = new ByteArrayOutputStream();
      ByteArrayOutputStream stderr = new ByteArrayOutputStream();
      int exit =
          new GridGrindCli().run(arguments, new ByteArrayInputStream(new byte[0]), stdout, stderr);
      return new Result(
          exit, stdout.toString(StandardCharsets.UTF_8), stderr.toString(StandardCharsets.UTF_8));
    }
    List<String> command = new ArrayList<>();
    command.add(Path.of(System.getProperty("java.home"), "bin", "java").toString());
    command.add("--illegal-native-access=deny");
    command.add("--illegal-final-field-mutation=deny");
    command.add("-jar");
    command.add(REPOSITORY.resolve("cli/build/jars/shadowJar/gridgrind.jar").toString());
    command.addAll(List.of(arguments));
    return runProcess(command, workspace, 60);
  }

  static Result runProcess(List<String> command, Path workspace, long timeoutSeconds)
      throws IOException, InterruptedException {
    Path stdout = Files.createTempFile(workspace, "process-stdout-", ".log");
    Path stderr = Files.createTempFile(workspace, "process-stderr-", ".log");
    try (Process process =
        new ProcessBuilder(command)
            .directory(workspace.toFile())
            .redirectOutput(stdout.toFile())
            .redirectError(stderr.toFile())
            .start()) {
      try {
        process.getOutputStream().close();
        if (!process.waitFor(timeoutSeconds, TimeUnit.SECONDS)) {
          process.destroyForcibly();
          process.waitFor();
          return fail(
              "CLI timed out after "
                  + timeoutSeconds
                  + " seconds: "
                  + command
                  + "\nstdout (tail):\n"
                  + readOutputTail(stdout)
                  + "\nstderr (tail):\n"
                  + readOutputTail(stderr));
        }
        return new Result(process.exitValue(), Files.readString(stdout), Files.readString(stderr));
      } finally {
        if (process.isAlive()) {
          process.destroyForcibly();
          process.waitFor();
        }
      }
    } finally {
      Files.deleteIfExists(stdout);
      Files.deleteIfExists(stderr);
    }
  }

  private static String readOutputTail(Path output) throws IOException {
    try (var stream = Files.newInputStream(output)) {
      stream.skipNBytes(Math.max(0, Files.size(output) - TIMEOUT_OUTPUT_BYTES));
      return new String(stream.readNBytes(TIMEOUT_OUTPUT_BYTES), StandardCharsets.UTF_8);
    }
  }

  record Result(int exit, String stdout, String stderr) {}
}
