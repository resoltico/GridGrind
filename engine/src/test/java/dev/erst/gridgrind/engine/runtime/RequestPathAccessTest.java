package dev.erst.gridgrind.engine.runtime;

import static dev.erst.gridgrind.testing.InjectedFailure.raiseInjectedFailure;
import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.problem.GridGrindWarningCode;
import dev.erst.gridgrind.core.problem.RequestWarningLocation;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookArtifactWriteDisposition;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import org.junit.jupiter.api.DynamicTest;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.TestFactory;
import org.junit.jupiter.api.condition.EnabledOnOs;
import org.junit.jupiter.api.condition.OS;
import org.junit.jupiter.api.io.TempDir;

/** Direct behavioral coverage for request-owned no-follow path capabilities. */
class RequestPathAccessTest {
  @TempDir Path executionRoot;

  @Test
  @EnabledOnOs(OS.WINDOWS)
  void publishesThroughOrdinaryTildeNames() throws Exception {
    Path staged = Files.write(executionRoot.resolve("staged.xlsx"), new byte[] {3, 2, 1});
    String output = "team~share/notes~v2.xlsx";
    try (RequestPathAccess access = requestPathAccess()) {
      access.prepareOutput(output, "persistence", WorkbookArtifactWriteDisposition.CREATE_NEW);
      access.publishOutput(
          staged,
          WorkbookArtifactWriteDisposition.CREATE_NEW,
          new dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome
              .StagedArtifactVerification());
    }
    assertArrayEquals(new byte[] {3, 2, 1}, Files.readAllBytes(executionRoot.resolve(output)));
  }

  @Test
  @EnabledOnOs(OS.WINDOWS)
  void refusesNewAliasShapedLeavesWithShortNameGuidance() throws Exception {
    try (RequestPathAccess access = requestPathAccess()) {
      var refusal =
          assertThrows(
              UnsafePathAccessException.class,
              () ->
                  access.prepareOutput(
                      "BUDGET~1.XLS",
                      "persistence",
                      WorkbookArtifactWriteDisposition.REPLACE_EXISTING));
      assertTrue(refusal.getMessage().contains("8.3 short name"));
      assertTrue(refusal.getMessage().contains("BUDGET~1.XLS"));
    }
    assertFalse(Files.exists(executionRoot.resolve("BUDGET~1.XLS")));
  }

  @Test
  @EnabledOnOs(OS.WINDOWS)
  void refusesTheShortAliasOfAnExistingFile() throws Exception {
    Path source = Files.writeString(executionRoot.resolve("LongExampleWorkbook.xlsx"), "content");
    Path alias = executionRoot.resolve("LONGEX~1.XLS");
    org.junit.jupiter.api.Assumptions.assumeTrue(
        Files.exists(alias) && Files.isSameFile(source, alias),
        "NTFS did not assign the expected 8.3 alias to the test file");
    try (RequestPathAccess access = requestPathAccess(source)) {
      var refusal =
          assertThrows(
              UnsafePathAccessException.class,
              () -> access.materializeRead(alias.toString(), "source", "test-", ".txt"));
      assertTrue(refusal.getMessage().contains("8.3 short name"));
      assertEquals(
          "content",
          Files.readString(access.materializeRead(source.toString(), "source", "test-", ".txt")));
    }
  }

  @Test
  void materializesAContainedAbsoluteReadAndReportsItsPortabilityWarning() throws Exception {
    Path source = Files.write(executionRoot.resolve("source.txt"), new byte[] {7, 8, 9});

    try (RequestPathAccess access = requestPathAccess()) {
      Path materialized =
          access.materializeRead(source.toString(), "cell text", "gridgrind-test-", ".txt");

      assertArrayEquals(new byte[] {7, 8, 9}, Files.readAllBytes(materialized));
      RequestPathAccess.MaterializedReadIdentity identity =
          access.materializedReadIdentities().getFirst();
      assertEquals("cell text", identity.role());
      assertEquals(source.toString(), identity.path());
      assertEquals(3, identity.byteSize());
      assertEquals(
          "66a6757151f8ee55db127716c7e3dce0be8074b64e20eda542e5c1e46ca9c41e", identity.sha256());
      assertEquals(
          GridGrindWarningCode.NON_PORTABLE_ABSOLUTE_PATH, access.warnings().getFirst().code());
      RequestWarningLocation.RequestPath location =
          assertInstanceOf(
              RequestWarningLocation.RequestPath.class, access.warnings().getFirst().location());
      assertEquals(source.toString(), location.path());
      assertEquals("cell text", location.pathRole());
    }
  }

  @Test
  void rejectsBothRelativeAndAbsoluteEscapePaths() throws Exception {
    Path outside = Files.createTempFile("gridgrind-outside-", ".txt");

    try (RequestPathAccess access = requestPathAccess()) {
      assertThrows(
          RequestPathEscapeException.class,
          () -> access.materializeRead("../outside.txt", "cell text", "gridgrind-test-", ".txt"));
      assertThrows(
          RequestPathEscapeException.class,
          () -> access.materializeRead(outside.toString(), "cell text", "gridgrind-test-", ".txt"));
    } finally {
      Files.deleteIfExists(outside);
    }
  }

  @Test
  void rejectsAContainedSymlinkRatherThanFollowingIt() throws Exception {
    Path target = Files.write(executionRoot.resolve("target.txt"), new byte[] {1});
    Path link = executionRoot.resolve("link.txt");
    Files.createSymbolicLink(link, target.getFileName());

    try (RequestPathAccess access = requestPathAccess(link)) {
      assertThrows(
          UnsafePathAccessException.class,
          () -> access.materializeRead("link.txt", "cell text", "gridgrind-test-", ".txt"));
    }
  }

  @Test
  void rejectsContainedReadsThatAreOutsideTheHostGrant() throws Exception {
    Files.write(executionRoot.resolve("source.txt"), new byte[] {1});
    ExecutionGrant grant =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of(),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.None(),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());

    try (RequestPathAccess access =
        new RequestPathAccess(
            executionRoot, (prefix, suffix) -> Files.createTempFile(prefix, suffix), grant)) {
      assertThrows(
          ExecutionAuthorityDeniedException.class,
          () -> access.materializeRead("source.txt", "source", "gridgrind-test-", ".txt"));
    }
  }

  @Test
  void publishesOnlyThroughThePreparedParentAndRejectsObservedTopologyReplacement()
      throws Exception {
    Path outputDirectory = Files.createDirectory(executionRoot.resolve("output"));
    Path staged = Files.write(executionRoot.resolve("staged.xlsx"), new byte[] {3, 2, 1});

    try (RequestPathAccess access = requestPathAccess()) {
      access.prepareOutput(
          "output/result.xlsx", "persistence", WorkbookArtifactWriteDisposition.CREATE_NEW);
      access.publishOutput(
          staged,
          WorkbookArtifactWriteDisposition.CREATE_NEW,
          new dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome
              .StagedArtifactVerification());
      assertArrayEquals(
          new byte[] {3, 2, 1}, Files.readAllBytes(outputDirectory.resolve("result.xlsx")));
    }

    try (RequestPathAccess access = requestPathAccess()) {
      access.prepareOutput(
          "output/replaced.xlsx", "persistence", WorkbookArtifactWriteDisposition.CREATE_NEW);
      Files.move(outputDirectory, executionRoot.resolve("replaced-output"));
      Files.createDirectory(outputDirectory);

      assertThrows(
          WorkbookPublicationException.class,
          () ->
              access.publishOutput(
                  staged,
                  WorkbookArtifactWriteDisposition.CREATE_NEW,
                  new dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome
                      .StagedArtifactVerification()));
    }
  }

  @Test
  void rejectsUnpreparedOutputAccessAndConflictingOrExistingOutputBindings() throws Exception {
    Path outputDirectory = Files.createDirectory(executionRoot.resolve("output"));
    Path existing = Files.write(outputDirectory.resolve("existing.xlsx"), new byte[] {1});

    try (RequestPathAccess access = requestPathAccess()) {
      assertEquals(executionRoot, access.executionRoot());
      assertThrows(IllegalStateException.class, access::outputPath);
      assertThrows(
          IllegalStateException.class,
          () ->
              access.publishOutput(
                  existing,
                  WorkbookArtifactWriteDisposition.CREATE_NEW,
                  new dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome
                      .StagedArtifactVerification()));
      assertThrows(
          OutputPathAlreadyExistsException.class,
          () ->
              access.prepareOutput(
                  "output/existing.xlsx",
                  "persistence",
                  WorkbookArtifactWriteDisposition.CREATE_NEW));
      access.prepareOutput(
          "output/replaced.xlsx", "persistence", WorkbookArtifactWriteDisposition.REPLACE_EXISTING);
      assertEquals(executionRoot.resolve("output/replaced.xlsx"), access.outputPath());
      access.prepareOutput(
          "output/replaced.xlsx", "persistence", WorkbookArtifactWriteDisposition.REPLACE_EXISTING);
      assertThrows(
          IllegalStateException.class,
          () ->
              access.prepareOutput(
                  "output/other.xlsx",
                  "persistence",
                  WorkbookArtifactWriteDisposition.REPLACE_EXISTING));
    }
  }

  @Test
  void keepsAnAfterPreflightOutputRaceClosed() throws Exception {
    Path outputDirectory = Files.createDirectory(executionRoot.resolve("output"));
    Path staged = Files.write(executionRoot.resolve("staged.xlsx"), new byte[] {3, 2, 1});

    try (RequestPathAccess access = requestPathAccess()) {
      access.prepareOutput(
          "output/race.xlsx", "persistence", WorkbookArtifactWriteDisposition.CREATE_NEW);
      Files.write(outputDirectory.resolve("race.xlsx"), new byte[] {9});

      assertThrows(
          WorkbookPublicationException.class,
          () ->
              access.publishOutput(
                  staged,
                  WorkbookArtifactWriteDisposition.CREATE_NEW,
                  new dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome
                      .StagedArtifactVerification()));
    }
  }

  @Test
  void rejectsAnExecutionRootSymlinkAndAPathThatNamesTheRoot() throws Exception {
    Path target = Files.createDirectory(executionRoot.resolve("target"));
    Path rootLink = executionRoot.resolve("root-link");
    Files.createSymbolicLink(rootLink, target.getFileName());

    try (RequestPathAccess access = requestPathAccess(executionRoot)) {
      assertThrows(
          UnsafePathAccessException.class,
          () -> access.materializeRead(".", "cell text", "gridgrind-test-", ".txt"));
    }
    assertThrows(
        UnsafePathAccessException.class,
        () ->
            new RequestPathAccess(
                    rootLink,
                    (prefix, suffix) -> Files.createTempFile(prefix, suffix),
                    ExecutionGrantTestSupport.noPublication(
                        List.of(), List.of(rootLink.resolve("file.txt"))))
                .materializeRead("file.txt", "cell text", "gridgrind-test-", ".txt"));
  }

  @Test
  void preservesThePrimaryCleanupFailureAndSuppressesSubsequentCleanupFailures() {
    java.io.IOException first = new java.io.IOException("first");
    java.io.IOException second = new java.io.IOException("second");

    java.io.IOException failure =
        assertThrows(
            java.io.IOException.class,
            () ->
                RequestPathAccess.closeAll(
                    List.of(
                        () -> raiseInjectedFailure(first), () -> raiseInjectedFailure(second))));

    assertEquals(first, failure);
    assertEquals(List.of(second), List.of(failure.getSuppressed()));
  }

  @Test
  void doesNotMaskAReadFailureWhenPrivateMaterializationCleanupAlsoFails() throws Exception {
    Files.write(executionRoot.resolve("source.txt"), new byte[] {1});
    Path invalidMaterialization = Files.createDirectory(executionRoot.resolve("not-a-file"));
    Files.write(invalidMaterialization.resolve("child"), new byte[] {2});

    try (RequestPathAccess access =
        new RequestPathAccess(
            executionRoot,
            (prefix, suffix) -> invalidMaterialization,
            ExecutionGrantTestSupport.noPublication(
                List.of(), List.of(executionRoot.resolve("source.txt"))))) {
      assertThrows(
          java.nio.file.FileSystemException.class,
          () -> access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt"));
    }

    assertTrue(Files.exists(invalidMaterialization));
  }

  @Test
  void treatsAnUnavailableMandatorySha256ProviderAsAnInternalRuntimeInvariantFailure()
      throws Exception {
    Path source = Files.write(executionRoot.resolve("source.txt"), new byte[] {1});

    IllegalStateException failure =
        assertThrows(
            IllegalStateException.class,
            () ->
                RequestPathDigest.sha256(
                    source,
                    algorithm ->
                        raiseInjectedFailure(
                            new java.security.NoSuchAlgorithmException(algorithm))));

    assertEquals("SHA-256 must be available in the Java runtime", failure.getMessage());
  }

  @Test
  void reusesPrivateMaterializationsAndRejectsDirectoryRolesAndUnknownLookupPaths()
      throws Exception {
    Path source = Files.write(executionRoot.resolve("source.txt"), new byte[] {1, 2});
    Files.createDirectory(executionRoot.resolve("source-directory"));
    Files.createDirectory(executionRoot.resolve("output-directory"));

    try (RequestPathAccess access = requestPathAccess(executionRoot.resolve("source-directory"))) {
      Path first = access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt");
      Path second = access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt");
      assertEquals(first, second);
      assertThrows(IllegalStateException.class, () -> access.materializedReadPath("missing.txt"));
      assertThrows(
          SourcePathIsDirectoryException.class,
          () -> access.materializeRead("source-directory", "source", "gridgrind-test-", ".xlsx"));
      assertThrows(
          OutputPathIsDirectoryException.class,
          () ->
              access.prepareOutput(
                  "output-directory", "persistence", WorkbookArtifactWriteDisposition.CREATE_NEW));
    }
    assertTrue(Files.exists(source));
  }

  @Test
  void closesSuccessfulPrivateMaterializationsInReverseOwnershipOrder() throws Exception {
    Files.write(executionRoot.resolve("source.txt"), new byte[] {1, 2});
    try (RequestPathAccess access = requestPathAccess()) {
      Path materialized =
          access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt");

      assertTrue(Files.isRegularFile(materialized));
      access.close();

      assertTrue(Files.notExists(materialized));
    }
  }

  @Test
  void exactHardlinkReadsRequireDistinctGrantsAndConsumeDistinctSnapshotBytes() throws Exception {
    Path source = Files.write(executionRoot.resolve("source.txt"), new byte[] {1, 2});
    Path hardlink = Files.createLink(executionRoot.resolve("hardlink.txt"), source);
    try (RequestPathAccess access = requestPathAccess()) {
      access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt");
      assertThrows(
          ExecutionAuthorityDeniedException.class,
          () -> access.materializeRead("hardlink.txt", "cell text", "gridgrind-test-", ".txt"));
    }
    var grant =
        new ExecutionGrant(
            2,
            List.of(
                new ExecutionGrant.ReadAuthority.File(source),
                new ExecutionGrant.ReadAuthority.File(hardlink)),
            List.of(),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.None(),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());
    try (RequestPathAccess access =
        new RequestPathAccess(executionRoot, Files::createTempFile, grant)) {
      Path first = access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt");
      assertEquals(
          first, access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt"));
      assertThrows(
          IllegalArgumentException.class,
          () -> access.materializeRead("hardlink.txt", "cell text", "gridgrind-test-", ".txt"));
      assertEquals(1, access.materializedReadIdentities().size());
    }
  }

  @TestFactory
  DynamicTest alternateSpellingsShareSnapshotAndOutputIdentityOnlyWhenTheHostResolvesThem()
      throws Exception {
    Path source = Files.write(executionRoot.resolve("source.txt"), new byte[] {1, 2});
    Path alias = executionRoot.resolve("SOURCE.TXT");
    boolean hostResolvesAlias = Files.exists(alias);
    return NativePathCase.select(
        new NativePathCase(
            hostResolvesAlias,
            "a native alias shares the immutable snapshot and collides",
            () -> {
              try (RequestPathAccess access = requestPathAccess()) {
                Path snapshot =
                    access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt");
                assertEquals(
                    snapshot,
                    access.materializeRead("SOURCE.TXT", "cell text", "gridgrind-test-", ".txt"));
                assertThrows(
                    OutputPathAlreadyExistsException.class,
                    () ->
                        access.prepareOutput(
                            "SOURCE.TXT",
                            "persistence",
                            WorkbookArtifactWriteDisposition.CREATE_NEW));
                assertImmutableSnapshot(access, source, snapshot, "SOURCE.TXT");
              }
            }),
        new NativePathCase(
            !hostResolvesAlias,
            "an absent spelling has distinct read and write authority",
            () -> {
              try (RequestPathAccess access = requestPathAccess()) {
                Path snapshot =
                    access.materializeRead("source.txt", "cell text", "gridgrind-test-", ".txt");
                assertThrows(
                    ExecutionAuthorityDeniedException.class,
                    () ->
                        access.materializeRead(
                            "SOURCE.TXT", "cell text", "gridgrind-test-", ".txt"));
                access.prepareOutput(
                    "SOURCE.TXT", "persistence", WorkbookArtifactWriteDisposition.CREATE_NEW);
                assertEquals(alias, access.outputPath());
                assertFalse(Files.exists(alias));
                assertImmutableSnapshot(access, source, snapshot, "source.txt");
              }
            }));
  }

  private static void assertImmutableSnapshot(
      RequestPathAccess access, Path source, Path snapshot, String spelling)
      throws java.io.IOException {
    assertEquals(1, access.materializedReadIdentities().size());
    Files.delete(source);
    assertEquals(snapshot, access.materializedReadPath(spelling));
    assertArrayEquals(new byte[] {1, 2}, Files.readAllBytes(snapshot));
  }

  private RequestPathAccess requestPathAccess(Path... additionalReadable)
      throws java.io.IOException {
    Path tempRoot = Files.createDirectories(executionRoot.resolve("private-temp"));
    return new RequestPathAccess(
        executionRoot,
        (prefix, suffix) -> Files.createTempFile(tempRoot, prefix, suffix),
        ExecutionGrantTestSupport.noPublication(
            List.of(),
            java.util.stream.Stream.concat(
                    java.util.stream.Stream.of(executionRoot.resolve("source.txt")),
                    java.util.Arrays.stream(additionalReadable))
                .toList()));
  }
}
