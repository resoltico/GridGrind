package dev.erst.gridgrind.cli.io;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.cli.command.GridGrindCliTestSupport;
import dev.erst.gridgrind.core.grant.AcceptancePolicy;
import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import dev.erst.gridgrind.testing.TestCleanup;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Optional;
import org.junit.jupiter.api.Test;

/** Focused coverage for request-rooted execution binding helpers. */
class CliExecutionBindingsFactoryTest extends GridGrindCliTestSupport {
  @Test
  void executionWorkingDirectoryPreservesRootPathsThatHaveNoParent() {
    Path root = Path.of("").toAbsolutePath().normalize().getRoot();
    assertNotNull(root);

    assertEquals(
        root,
        CliExecutionBindingsFactory.executionWorkingDirectory(Optional.of(root), Optional.empty()));
  }

  @Test
  void executionWorkingDirectoryUsesExplicitExecutionRootForStdinRequests() {
    Path workspace = Path.of("tmp", "workspace-root");

    assertEquals(
        workspace.toAbsolutePath().normalize(),
        CliExecutionBindingsFactory.executionWorkingDirectory(
            Optional.empty(), Optional.of(workspace)));
  }

  @Test
  void executionWorkingDirectoryRejectsStdinRequestsWithoutAnExplicitExecutionRoot() {
    IllegalArgumentException exception =
        org.junit.jupiter.api.Assertions.assertThrows(
            IllegalArgumentException.class,
            () ->
                CliExecutionBindingsFactory.executionWorkingDirectory(
                    Optional.empty(), Optional.empty()));

    assertEquals("executionRootPath must be present", exception.getMessage());
  }

  @Test
  void tempRootParentDefaultsUnderTheSystemTempDirectory() throws IOException {
    Path systemTemp = Path.of(System.getProperty("java.io.tmpdir")).toAbsolutePath().normalize();

    assertEquals(systemTemp, CliExecutionBindingsFactory.tempRootParent(Optional.empty()));
  }

  @Test
  void createManagedTempRootUsesTheExplicitOverrideWhenPresent() throws IOException {
    Path scratch = Path.of("tmp", "scratch-root");
    CliExecutionBindingsFactory.ManagedTempRoot managedTempRoot =
        CliExecutionBindingsFactory.createManagedTempRoot(Optional.of(scratch));

    try (java.io.Closeable _ =
        () -> CliExecutionBindingsFactory.deleteTreeIfExists(managedTempRoot.root())) {
      assertEquals(
          scratch.toAbsolutePath().normalize(),
          managedTempRoot.root().getParent().toAbsolutePath().normalize());
      assertTrue(Files.isDirectory(managedTempRoot.root()));
    }
  }

  @Test
  void managedRequestInputsCleanupRemovesTheOwnedScratchTree() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-cli-bindings-", ".json");
    Path grantPath = writeNoOpGrant();
    Path tempRoot;
    try (CliExecutionBindingsFactory.ManagedRequestInputs bindings =
        CliExecutionBindingsFactory.create(
            Optional.of(requestPath),
            Optional.empty(),
            Optional.empty(),
            Optional.of(grantPath),
            Optional.empty(),
            dev.erst.gridgrind.core.catalog.GridGrindProtocolCatalog.requestTemplate(),
            java.io.InputStream.nullInputStream())) {
      tempRoot = bindings.inputs().tempRoot();

      assertTrue(Files.isDirectory(tempRoot));
    }

    assertTrue(Files.notExists(tempRoot));
    Files.deleteIfExists(grantPath);
  }

  @Test
  void managedRequestInputsCleanupRetainsTheHostSelectedExplicitParent() throws IOException {
    Path requestPath = Files.createTempFile("gridgrind-cli-bindings-parent-", ".json");
    Path grantPath = writeNoOpGrant();
    Path explicitParent = Path.of("tmp", "gridgrind-cli-created-parent");
    try (CliExecutionBindingsFactory.ManagedRequestInputs bindings =
        CliExecutionBindingsFactory.create(
            Optional.of(requestPath),
            Optional.empty(),
            Optional.of(explicitParent),
            Optional.of(grantPath),
            Optional.empty(),
            dev.erst.gridgrind.core.catalog.GridGrindProtocolCatalog.requestTemplate(),
            java.io.InputStream.nullInputStream())) {
      assertTrue(Files.isDirectory(bindings.inputs().tempRoot()));
    }

    assertTrue(Files.isDirectory(explicitParent.toAbsolutePath().normalize()));
    Files.deleteIfExists(grantPath);
  }

  @Test
  void deleteTreeIfExistsAllowsNullRoots() {
    assertDoesNotThrow(() -> CliExecutionBindingsFactory.deleteTreeIfExists(null));
  }

  @Test
  void deleteTreeIfExistsSwallowsMissingRoots() {
    Path missing = Path.of("tmp", "gridgrind-missing-root-for-cleanup");
    assertDoesNotThrow(() -> CliExecutionBindingsFactory.deleteTreeIfExists(missing));
  }

  @Test
  void ownedTreeDeletionRemovesEveryChild() throws Exception {
    Path nonEmptyDirectory = Files.createTempDirectory("gridgrind-cli-non-empty-dir-");
    Files.writeString(nonEmptyDirectory.resolve("child.txt"), "content");

    CliExecutionBindingsFactory.deleteTreeIfExists(nonEmptyDirectory);
    assertFalse(Files.exists(nonEmptyDirectory));
  }

  @Test
  void tempRootParentRejectsMissingSystemTempProperty() {
    String previous = System.getProperty("java.io.tmpdir");
    try (TestCleanup _ = () -> restoreSystemTempProperty(previous)) {
      System.clearProperty("java.io.tmpdir");
      IOException exception =
          assertThrows(
              IOException.class,
              () -> CliExecutionBindingsFactory.tempRootParent(Optional.empty()));

      assertEquals("System temporary-file root is unavailable", exception.getMessage());
    }
  }

  @Test
  void tempRootParentRejectsBlankSystemTempProperty() {
    String previous = System.getProperty("java.io.tmpdir");
    try (TestCleanup _ = () -> restoreSystemTempProperty(previous)) {
      System.setProperty("java.io.tmpdir", "   ");
      IOException exception =
          assertThrows(
              IOException.class,
              () -> CliExecutionBindingsFactory.tempRootParent(Optional.empty()));

      assertEquals("System temporary-file root is unavailable", exception.getMessage());
    }
  }

  @Test
  void capturesStandardInputForRequestsThatRequireItWithoutASecretProvider() throws IOException {
    Path workspace = Files.createTempDirectory("gridgrind-cli-standard-input-");
    byte[] standardInput = "Quarterly planning".getBytes(StandardCharsets.UTF_8);

    try (CliExecutionBindingsFactory.ManagedRequestInputs bindings =
        CliExecutionBindingsFactory.create(
            Optional.empty(),
            Optional.of(workspace),
            Optional.empty(),
            Optional.empty(),
            Optional.empty(),
            standardInputRequest(),
            new ByteArrayInputStream(standardInput))) {
      assertArrayEquals(
          standardInput,
          bindings.inputs().standardInputSource().orElseThrow().open().readAllBytes());
      assertTrue(bindings.inputs().secretResolver().isEmpty());
      ExecutionGrant deniedGrant = (ExecutionGrant) bindings.inputs().executionGrant();
      assertTrue(deniedGrant.operationIds().isEmpty());
    } finally {
      CliExecutionBindingsFactory.deleteTreeIfExists(workspace);
    }
  }

  @Test
  void capturesStandardInputAndSecretsWhenTheHostSuppliesBothBindings() throws IOException {
    Path workspace = Files.createTempDirectory("gridgrind-cli-standard-input-secret-");
    Path provider = Files.createDirectory(workspace.resolve("secrets"));
    Files.writeString(provider.resolve("report-password"), "confidential");
    byte[] standardInput = "Quarterly planning".getBytes(StandardCharsets.UTF_8);

    try (CliExecutionBindingsFactory.ManagedRequestInputs bindings =
        CliExecutionBindingsFactory.create(
            Optional.empty(),
            Optional.of(workspace),
            Optional.empty(),
            Optional.empty(),
            Optional.of(provider),
            standardInputRequest(),
            new ByteArrayInputStream(standardInput))) {
      assertArrayEquals(
          standardInput,
          bindings.inputs().standardInputSource().orElseThrow().open().readAllBytes());
      assertArrayEquals(
          "confidential".toCharArray(),
          bindings
              .inputs()
              .secretResolver()
              .orElseThrow()
              .resolve(new dev.erst.gridgrind.core.source.SecretReference("report-password")));
    } finally {
      CliExecutionBindingsFactory.deleteTreeIfExists(workspace);
    }
  }

  @Test
  void rejectsUnreadableGrantBeforeCreatingOwnedScratchSpace() throws IOException {
    Path workspace = Files.createTempDirectory("gridgrind-cli-grant-failure-");
    Path missingGrant = workspace.resolve("missing-grant.json");
    Path scratchParent = workspace.resolve("scratch");

    try (java.io.Closeable _ = () -> CliExecutionBindingsFactory.deleteTreeIfExists(workspace)) {
      CliAuthorityIOException exception =
          assertThrows(
              CliAuthorityIOException.class,
              () ->
                  CliExecutionBindingsFactory.create(
                      Optional.empty(),
                      Optional.of(workspace),
                      Optional.of(scratchParent),
                      Optional.of(missingGrant),
                      Optional.empty(),
                      standardInputRequest(),
                      InputStream.nullInputStream()));

      assertEquals(missingGrant, exception.authorityPath());
      assertEquals(
          missingGrant.toString(),
          org.junit.jupiter.api.Assertions.assertInstanceOf(
                  java.nio.file.NoSuchFileException.class, exception.getCause())
              .getFile());
      assertTrue(Files.notExists(scratchParent));
    }
  }

  @Test
  void rejectsAnUnreadableSecretProviderBeforeCreatingOwnedScratchSpace() throws IOException {
    Path workspace = Files.createTempDirectory("gridgrind-cli-secret-failure-");
    Path missingProvider = workspace.resolve("missing-provider");
    Path scratchParent = workspace.resolve("scratch");

    try (java.io.Closeable _ = () -> CliExecutionBindingsFactory.deleteTreeIfExists(workspace)) {
      CliSecretReadException exception =
          assertThrows(
              CliSecretReadException.class,
              () ->
                  CliExecutionBindingsFactory.create(
                      Optional.empty(),
                      Optional.of(workspace),
                      Optional.of(scratchParent),
                      Optional.empty(),
                      Optional.of(missingProvider),
                      standardInputRequest(),
                      InputStream.nullInputStream()));

      assertEquals(missingProvider.toString(), exception.referenceId());
      assertTrue(Files.notExists(scratchParent));
    }
  }

  private static Path writeNoOpGrant() throws IOException {
    Path grantPath = Files.createTempFile("gridgrind-cli-grant-", ".json");
    ExecutionGrant grant =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of(),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.None(),
            List.of(),
            new AcceptancePolicy.MinimumOnly());
    Files.write(grantPath, dev.erst.gridgrind.cli.render.GridGrindCliJson.writeBytes(grant));
    return grantPath;
  }

  private static WorkbookPlan standardInputRequest() {
    return GridGrindJson.analyzeRequest(
            minimalRequestJson(
                    "{ \"type\": \"NEW\" }",
                    "{ \"type\": \"NONE\" }",
                    """
                    [
                      {
                        "stepId": "set-title",
                        "target": { "type": "CELL_BY_ADDRESS", "sheetName": "Budget", "address": "A1" },
                        "action": {
                          "type": "SET_CELL",
                          "value": { "type": "TEXT", "value": { "type": "STANDARD_INPUT" } }
                        }
                      }
                    ]
                    """)
                .getBytes(StandardCharsets.UTF_8))
        .requireCompletePlan();
  }

  private static void restoreSystemTempProperty(String previous) {
    if (previous == null) {
      System.clearProperty("java.io.tmpdir");
      return;
    }
    System.setProperty("java.io.tmpdir", previous);
  }
}
