package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import org.junit.jupiter.api.condition.EnabledOnOs;
import org.junit.jupiter.api.condition.OS;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.MethodSource;

/** Checks response and scratch path parsing against the same device-name cases. */
@EnabledOnOs(OS.WINDOWS)
class CliWindowsDevicePathTest {
  @TempDir Path root;

  @ParameterizedTest
  @MethodSource("dev.erst.gridgrind.testing.WindowsDeviceNameCases#reserved")
  void refusesDeviceNamesInResponseAndScratchPaths(String name) {
    Path target = root.resolve(name);
    assertReserved("--response", target);
    assertReserved("--temp-root", target);
  }

  @ParameterizedTest
  @MethodSource("dev.erst.gridgrind.testing.WindowsDeviceNameCases#ordinary")
  void acceptsOrdinaryNamesInResponseAndScratchPaths(String name) throws IOException {
    Path target = Files.createDirectory(root.resolve(name));
    assertEquals(
        target,
        CliPathArguments.requirePathValue("--response", target.toString(), "response path", false));
    assertEquals(
        target,
        CliPathArguments.requirePathValue("--temp-root", target.toString(), "scratch path", false));
  }

  private static void assertReserved(String option, Path target) {
    var refusal =
        assertThrows(
            CliArgumentsException.class,
            () -> CliPathArguments.requirePathValue(option, target.toString(), option, false));
    assertEquals(ArgumentFailure.RESERVED_DEVICE, refusal.failure());
  }
}
