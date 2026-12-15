package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertThrows;

import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.MethodSource;

/** Checks device-name handling at the workbook path boundary. */
class WindowsWorkbookPathTest {
  @ParameterizedTest
  @MethodSource("dev.erst.gridgrind.testing.WindowsDeviceNameCases#reserved")
  void refusesDeviceNamesInWorkbookPaths(String name) {
    assertThrows(UnsafePathAccessException.class, () -> WindowsWorkbookPath.validateSpelling(name));
  }

  @ParameterizedTest
  @MethodSource("dev.erst.gridgrind.testing.WindowsDeviceNameCases#ordinary")
  void acceptsOrdinaryNamesInWorkbookPaths(String name) {
    assertDoesNotThrow(() -> WindowsWorkbookPath.validateSpelling(name));
  }
}
