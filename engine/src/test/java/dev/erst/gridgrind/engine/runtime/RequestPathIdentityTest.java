package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.*;

import java.nio.file.Files;
import java.nio.file.Path;
import org.junit.jupiter.api.DynamicTest;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.TestFactory;
import org.junit.jupiter.api.io.TempDir;

/** Native directory-entry evidence, independent of presentation spelling and file contents. */
class RequestPathIdentityTest {
  @TempDir Path root;

  @Test
  @org.junit.jupiter.api.condition.EnabledOnOs(org.junit.jupiter.api.condition.OS.WINDOWS)
  void windowsGrantMatchesTheCanonicalParentAndAsciiLeafCase() throws Exception {
    Files.createDirectory(root.resolve("Mixed Directory"));
    RequestPathIdentity identity = new RequestPathIdentity(root);
    Path requested = identity.resolve("Mixed Directory/case.xlsx");
    assertTrue(identity.matchesGrant(root.resolve("MIXED DIRECTORY/CASE.XLSX"), requested));
    assertFalse(identity.matchesGrant(root.resolve("Other Directory/CASE.XLSX"), requested));
    Path unicode = identity.resolve("Mixed Directory/報告.xlsx");
    assertTrue(identity.matchesGrant(root.resolve("MIXED DIRECTORY/報告.XLSX"), unicode));
    assertFalse(identity.matchesGrant(root.resolve("MIXED DIRECTORY/報各.XLSX"), unicode));
  }

  @Test
  void exactHardlinksRemainDifferentResourcesAndUnusedGrantsStayInert() throws Exception {
    Path first = Files.writeString(root.resolve("First.txt"), "one");
    Path second = Files.createLink(root.resolve("Second.txt"), first);
    RequestPathIdentity identity = new RequestPathIdentity(root);
    assertEquals(first, identity.resolve("First.txt"));
    assertEquals(second, identity.resolve("Second.txt"));
    assertFalse(identity.matchesGrant(first, second));
    assertFalse(identity.matchesGrant(root.resolve("absent.txt"), second));
    assertFalse(identity.matchesGrant(root.getParent().resolve("outside.txt"), second));
    assertTrue(identity.matchesGrant(second, second));
  }

  @TestFactory
  DynamicTest caseAndUnicodeSpellingsShareAnIdentityOnlyWhenTheHostResolvesThem() throws Exception {
    Path file = Files.writeString(root.resolve("Caf\u00e9.txt"), "one");
    RequestPathIdentity identity = new RequestPathIdentity(root);
    Path alias = root.resolve("CAFE\u0301.TXT");
    boolean hostResolvesAlias = Files.exists(alias);
    return NativePathCase.select(
        new NativePathCase(
            hostResolvesAlias,
            "a native alias uses its stored spelling",
            () -> {
              assertEquals(file, identity.resolve(alias.toString()));
              assertTrue(identity.matchesGrant(alias, file));
              Files.createLink(root.resolve("Other.txt"), file);
              RequestPathIdentity fresh = new RequestPathIdentity(root);
              assertThrows(UnsafePathAccessException.class, () -> fresh.resolve(alias.toString()));
              assertEquals(file, fresh.resolve(file.toString()));
            }),
        new NativePathCase(
            !hostResolvesAlias,
            "an absent spelling has a distinct identity",
            () -> {
              assertEquals(alias, identity.resolve(alias.toString()));
              assertFalse(identity.matchesGrant(alias, file));
            }));
  }

  @TestFactory
  DynamicTest alternateRootSpellingNeedsAnEquivalentAdmittedEntryChain() throws Exception {
    Path directory = Files.createDirectory(root.resolve("MixedRoot"));
    Path source = Files.writeString(directory.resolve("Input.txt"), "one");
    RequestPathIdentity identity = new RequestPathIdentity(directory);
    Path alias = root.resolve("MIXEDROOT").resolve("INPUT.TXT");
    boolean hostResolvesAlias = Files.exists(alias);
    return NativePathCase.select(
        new NativePathCase(
            hostResolvesAlias,
            "a native root alias qualifies against admitted entries",
            () -> assertEquals(source, identity.resolve(alias.toString()))),
        new NativePathCase(
            !hostResolvesAlias,
            "an unavailable root spelling cannot escape",
            () ->
                assertThrows(
                    RequestPathEscapeException.class, () -> identity.resolve(alias.toString()))));
  }

  @Test
  void symbolicRootAliasRefusesEvenWhenItsTargetIsAdmitted() throws Exception {
    Path directory = Files.createDirectory(root.resolve("MixedRoot"));
    Files.writeString(directory.resolve("Input.txt"), "one");
    RequestPathIdentity identity = new RequestPathIdentity(directory);
    Path symbolic = Files.createSymbolicLink(root.resolve("alternate"), directory.getFileName());
    assertThrows(
        UnsafePathAccessException.class,
        () -> identity.resolve(symbolic.resolve("Input.txt").toString()));
  }

  @Test
  void absentSuffixesKeepExactNamesAndDescendantSymlinksRefuse() throws Exception {
    RequestPathIdentity identity = new RequestPathIdentity(root);
    assertEquals(root.resolve("New/Book.xlsx"), identity.resolve("New/Book.xlsx"));
    assertFalse(
        identity.matchesGrant(root.resolve("New/book.xlsx"), root.resolve("New/Book.xlsx")));
    Path target = Files.writeString(root.resolve("target"), "one");
    Files.createSymbolicLink(root.resolve("link"), target.getFileName());
    assertThrows(UnsafePathAccessException.class, () -> identity.resolve("link"));
    assertThrows(RequestPathEscapeException.class, () -> identity.resolve("../outside"));
  }

  @Test
  void canonicalAccessNeedsOnlyTraversalPermissionAboveTheAdmittedRoot() throws Exception {
    Path ancestor = Files.createDirectory(root.resolve("traverse-only"));
    Path work = Files.createDirectory(ancestor.resolve("Work"));
    Path source = Files.writeString(work.resolve("input"), "one");
    var permissions = Files.getPosixFilePermissions(ancestor);
    try (AutoCloseable _ = () -> Files.setPosixFilePermissions(ancestor, permissions)) {
      Files.setPosixFilePermissions(
          ancestor, java.util.Set.of(java.nio.file.attribute.PosixFilePermission.OWNER_EXECUTE));
      var identity = new RequestPathIdentity(work);
      assertEquals(source, identity.resolve("input"));
      assertEquals(source, identity.resolve(source.toString()));
    }
  }

  @TestFactory
  DynamicTest alternateRootProofRequiresReadableAncestorMetadata() throws Exception {
    Path ancestor = Files.createDirectory(root.resolve("traverse-only"));
    Path work = Files.createDirectory(ancestor.resolve("Work"));
    Path source = Files.writeString(work.resolve("input"), "one");
    Path alias = ancestor.resolve("WORK/input");
    RequestPathIdentity identity = new RequestPathIdentity(work);
    try (AutoCloseable _ = restrictToTraversal(ancestor)) {
      boolean readable = Files.isReadable(ancestor);
      boolean hostResolvesAlias = Files.exists(alias);
      DynamicTest behavior =
          NativePathCase.select(
              new NativePathCase(
                  !readable,
                  "a traversal-only ancestor cannot prove an alternate root",
                  () ->
                      assertThrows(
                          java.nio.file.AccessDeniedException.class,
                          () -> identity.resolve(alias.toString()))),
              new NativePathCase(
                  readable && hostResolvesAlias,
                  "a readable ancestor can prove a native root alias",
                  () -> assertEquals(source, identity.resolve(alias.toString()))),
              new NativePathCase(
                  readable && !hostResolvesAlias,
                  "readable metadata cannot qualify an unavailable root",
                  () ->
                      assertThrows(
                          RequestPathEscapeException.class,
                          () -> identity.resolve(alias.toString()))));
      return DynamicTest.dynamicTest(
          behavior.getDisplayName(),
          () -> {
            try (AutoCloseable _ = restrictToTraversal(ancestor)) {
              behavior.getExecutable().execute();
              assertEquals(source, identity.resolve(source.toString()));
            }
          });
    }
  }

  private static AutoCloseable restrictToTraversal(Path ancestor) throws java.io.IOException {
    var permissions = Files.getPosixFilePermissions(ancestor);
    Files.setPosixFilePermissions(
        ancestor, java.util.Set.of(java.nio.file.attribute.PosixFilePermission.OWNER_EXECUTE));
    return () -> Files.setPosixFilePermissions(ancestor, permissions);
  }

  @Test
  void immutableLookupDoesNotReopenTheDeletedSourceAndRootReplacementRefuses() throws Exception {
    Path directory = Files.createDirectory(root.resolve("work"));
    Path source = Files.writeString(directory.resolve("input"), "one");
    RequestPathIdentity identity = new RequestPathIdentity(directory);
    assertEquals(source, identity.resolve("input"));
    Files.delete(source);
    assertEquals(source, identity.previouslyResolved("input"));
    Files.move(directory, root.resolve("original"));
    Files.createDirectory(directory);
    assertThrows(UnsafePathAccessException.class, () -> identity.resolve("input"));
  }
}
