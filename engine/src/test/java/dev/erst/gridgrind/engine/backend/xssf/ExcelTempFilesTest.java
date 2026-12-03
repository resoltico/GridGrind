package dev.erst.gridgrind.engine.backend.xssf;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.testing.TestCleanup;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import org.junit.jupiter.api.Test;

/** Regression coverage for the package-owned managed temp-file factory. */
class ExcelTempFilesTest {
  @Test
  void managedTempFilesUseDedicatedGridGrindRoots() throws IOException {
    Path tempFile = ManagedTempFiles.createManagedTempFile("gridgrind-managed-", ".xlsx");
    Path tempDirectory = ManagedTempFiles.createManagedTempDirectory("gridgrind-managed-dir-");
    try (java.io.Closeable _ =
        () -> {
          Files.deleteIfExists(tempFile);
          Files.deleteIfExists(tempDirectory);
        }) {
      assertTrue(Files.exists(tempFile));
      assertTrue(tempFile.getFileName().toString().startsWith("gridgrind-managed-"));
      assertTrue(tempFile.getFileName().toString().endsWith(".xlsx"));
      assertEquals("gridgrind", tempFile.getParent().getFileName().toString());
      assertTrue(Files.isDirectory(tempDirectory));
      assertEquals("gridgrind", tempDirectory.getParent().getFileName().toString());
    }
  }

  @Test
  void managedTempFilesUseExplicitRootsWhenSupplied(
      @org.junit.jupiter.api.io.TempDir Path explicitRoot) throws IOException {
    Path tempFile =
        ManagedTempFiles.createManagedTempFile(explicitRoot, "gridgrind-explicit-", ".xlsx");
    Path tempDirectory =
        ManagedTempFiles.createManagedTempDirectory(explicitRoot, "gridgrind-explicit-dir-");
    assertTrue(tempFile.startsWith(explicitRoot.toAbsolutePath().normalize()));
    assertTrue(tempDirectory.startsWith(explicitRoot.toAbsolutePath().normalize()));
  }

  @Test
  void managedTempFilesRejectBrokenSystemTempRootsInsteadOfFallingBackToUserHome()
      throws IOException {
    Path invalidSystemTemp = Files.createTempFile("gridgrind-temp-root-file-", ".tmp");
    String originalSystemTemp = System.getProperty("java.io.tmpdir");
    System.setProperty("java.io.tmpdir", invalidSystemTemp.toString());
    try (java.io.Closeable _ =
        () -> {
          restoreProperty("java.io.tmpdir", originalSystemTemp);
          Files.deleteIfExists(invalidSystemTemp);
        }) {
      assertThrows(
          IOException.class,
          () -> ManagedTempFiles.createManagedTempFile("gridgrind-fallback-", ".xlsx"));
      assertThrows(
          IOException.class,
          () -> ManagedTempFiles.createManagedTempDirectory("gridgrind-fallback-dir-"));
    }
  }

  @Test
  void managedTempFilesRejectNullsAndFailWhenNoCandidateRootExists() {
    assertThrows(
        NullPointerException.class, () -> ManagedTempFiles.createManagedTempFile(null, ".xlsx"));
    assertThrows(
        NullPointerException.class, () -> ManagedTempFiles.createManagedTempFile("prefix-", null));
    assertThrows(
        NullPointerException.class, () -> ManagedTempFiles.createManagedTempDirectory(null));

    String originalSystemTemp = System.getProperty("java.io.tmpdir");
    System.setProperty("java.io.tmpdir", "");
    try (TestCleanup _ = () -> restoreProperty("java.io.tmpdir", originalSystemTemp)) {
      assertThrows(
          IOException.class,
          () -> ManagedTempFiles.createManagedTempFile("gridgrind-none-", ".xlsx"));
      assertThrows(
          IOException.class,
          () -> ManagedTempFiles.createManagedTempDirectory("gridgrind-none-dir-"));
    }
  }

  @Test
  void managedTempFilesPropagateSystemTempFailures() throws IOException {
    Path invalidSystemTemp = Files.createTempFile("gridgrind-bad-system-root-", ".tmp");
    String originalSystemTemp = System.getProperty("java.io.tmpdir");
    System.setProperty("java.io.tmpdir", invalidSystemTemp.toString());
    try (java.io.Closeable _ =
        () -> {
          restoreProperty("java.io.tmpdir", originalSystemTemp);
          Files.deleteIfExists(invalidSystemTemp);
        }) {
      IOException fileFailure =
          assertThrows(
              IOException.class,
              () -> ManagedTempFiles.createManagedTempFile("gridgrind-fail-", ".tmp"));
      assertEquals(0, fileFailure.getSuppressed().length);

      IOException directoryFailure =
          assertThrows(
              IOException.class,
              () -> ManagedTempFiles.createManagedTempDirectory("gridgrind-fail-dir-"));
      assertEquals(0, directoryFailure.getSuppressed().length);
    }
  }

  private static void restoreProperty(String name, String value) {
    if (value == null) {
      System.clearProperty(name);
    } else {
      System.setProperty(name, value);
    }
  }
}
