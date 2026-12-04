package dev.erst.gridgrind.cli.golden;

import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.nio.file.Path;
import java.util.List;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.opentest4j.AssertionFailedError;

/** Verifies timeout diagnostics from a real child process. */
class GoldenLauncherTest {
  @Test
  void timeoutIncludesTheEndOfBothCapturedStreams(@TempDir Path workspace) {
    var command =
        List.of(
            Path.of(System.getProperty("java.home"), "bin", "java").toString(),
            "-cp",
            System.getProperty("java.class.path"),
            SlowChild.class.getName());
    var failure =
        assertThrows(
            AssertionFailedError.class, () -> GoldenLauncher.runProcess(command, workspace, 4));

    String message = failure.getMessage();
    assertTrue(message.contains("stdout-tail"));
    assertTrue(message.contains("stderr-tail"));
    assertFalse(message.contains("stdout-prefix"));
    assertFalse(message.contains("stderr-prefix"));
  }

  /** Writes both streams before waiting for the launcher to terminate the process. */
  @SuppressWarnings("PMD.PublicMemberInNonPublicType")
  public static final class SlowChild {
    private SlowChild() {}

    @SuppressWarnings("PMD.SystemPrintln")
    public static void main(String[] args) throws InterruptedException {
      String padding = "x".repeat(17_000);
      System.out.println("stdout-prefix" + padding + "stdout-tail");
      System.err.println("stderr-prefix" + padding + "stderr-tail");
      Thread.sleep(60_000);
    }
  }
}
