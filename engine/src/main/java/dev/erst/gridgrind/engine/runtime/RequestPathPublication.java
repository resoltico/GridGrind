package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookArtifactWriteDisposition;
import java.io.IOException;
import java.nio.file.AccessDeniedException;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.FileSystemException;
import java.nio.file.Files;
import java.nio.file.LinkOption;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.nio.file.StandardOpenOption;
import java.util.Objects;
import java.util.Optional;
import java.util.UUID;

/** Publishes one verified staged artifact without exposing a partial final destination. */
public final class RequestPathPublication {
  private final PublicationFileOperations.FileForcer fileForcer;
  private final PublicationFacts facts;
  private final PublicationCommitter committer;
  private final SiblingWriter siblingWriter;

  RequestPathPublication() {
    this(RequestPathPublication::commitAtomically, RequestPathPublication::copySibling);
  }

  RequestPathPublication(PublicationCommitter committer) {
    this(committer, RequestPathPublication::copySibling);
  }

  RequestPathPublication(PublicationFacts facts) {
    this(facts, RequestPathPublication::commitAtomically, RequestPathPublication::copySibling);
  }

  RequestPathPublication(PublicationCommitter committer, SiblingWriter siblingWriter) {
    this(new PublicationFacts(), committer, siblingWriter);
  }

  RequestPathPublication(
      PublicationCommitter committer,
      SiblingWriter siblingWriter,
      PublicationFileOperations.FileForcer fileForcer) {
    this(new PublicationFacts(), committer, siblingWriter, fileForcer);
  }

  private RequestPathPublication(
      PublicationFacts facts, PublicationCommitter committer, SiblingWriter siblingWriter) {
    this(facts, committer, siblingWriter, channel -> channel.force(true));
  }

  private RequestPathPublication(
      PublicationFacts facts,
      PublicationCommitter committer,
      SiblingWriter siblingWriter,
      PublicationFileOperations.FileForcer fileForcer) {
    this.fileForcer = Objects.requireNonNull(fileForcer);
    this.facts = Objects.requireNonNull(facts);
    this.committer = Objects.requireNonNull(committer, "committer must not be null");
    this.siblingWriter = Objects.requireNonNull(siblingWriter, "siblingWriter must not be null");
  }

  PublicationAttempt publish(
      RequestPathBinding binding,
      Path stagedArtifact,
      WorkbookArtifactWriteDisposition disposition,
      PublicationOutcome.StagedArtifactVerification stagedArtifactVerification) {
    Objects.requireNonNull(binding, "binding must not be null");
    Objects.requireNonNull(stagedArtifact, "stagedArtifact must not be null");
    Objects.requireNonNull(disposition, "disposition must not be null");
    Objects.requireNonNull(
        stagedArtifactVerification, "stagedArtifactVerification must not be null");

    Optional<Path> siblingName = Optional.empty();
    boolean preserveSibling = false;
    PublicationCommitState commitState = new PublicationCommitNotAttempted();
    try (DestinationWriterLock ignored = DestinationWriterLock.acquire(binding)) {
      binding.reverifyPublicationTarget();
      WorkbookArtifactWriteDisposition atomicDisposition = disposition;
      PublicationFileOperations.ArtifactDigest stagedDigest =
          PublicationFileOperations.digest(stagedArtifact);
      Path createdSibling = nextSiblingName();
      siblingName = Optional.of(createdSibling);
      siblingWriter.write(stagedArtifact, binding, createdSibling);
      PublicationFileOperations.ArtifactDigest siblingDigest =
          PublicationFileOperations.digest(binding.openSiblingReadChannel(createdSibling));
      if (!siblingDigest.equals(stagedDigest)) {
        return failedAttempt(
            binding.resolvedPath(),
            commitState,
            new IOException("private publication sibling digest differs from staged artifact"));
      }
      binding.reverifyPublicationTarget();
      if (atomicDisposition == WorkbookArtifactWriteDisposition.CREATE_NEW) {
        requireQualifiedNoClobberProvider(binding.siblingPath(createdSibling));
      }
      commitState =
          new PublicationCommitAttempted(
              atomicDisposition == WorkbookArtifactWriteDisposition.CREATE_NEW,
              binding.hasExistingLeaf()
                  ? PublicationOutcome.DestinationState.PRESERVED
                  : PublicationOutcome.DestinationState.ABSENT);
      facts.attempting(binding.resolvedPath().toString());
      committer.commit(
          binding.siblingPath(createdSibling), binding.resolvedPath(), atomicDisposition);
      facts.returnedSuccessfully(binding.resolvedPath().toString());
      commitState = new PublicationCommitCompleted();
      var published = publishedAttempt(binding, stagedDigest, stagedArtifactVerification);
      facts.established(published.outcome());
      return published;
    } catch (IOException exception) {
      FailedPublicationAttempt failure =
          failedAttempt(binding.resolvedPath(), commitState, exception);
      preserveSibling =
          commitState instanceof PublicationCommitAttempted
              && failure.outcome() instanceof PublicationOutcome.Uncertain;
      return failure;
    } finally {
      if (!preserveSibling) {
        siblingName.ifPresent(sibling -> cleanupSibling(binding, sibling));
      }
    }
  }

  @SuppressWarnings({"PMD.ExceptionAsFlowControl", "PMD.UnusedLocalVariable"})
  // Digest failures go through the commit-state mapping; the lock closes at scope exit.
  PublicationAttempt publish(
      WindowsWorkbookPath binding,
      Path stagedArtifact,
      WorkbookArtifactWriteDisposition disposition,
      PublicationOutcome.StagedArtifactVerification verification) {
    Path path = binding.resolvedPath();
    PublicationCommitState state = new PublicationCommitNotAttempted();
    try (WindowsFileCalls.Handle lock = binding.lockDestination();
        WindowsWorkbookPath.Stage sibling = binding.stage()) {
      PublicationFileOperations.ArtifactDigest digest =
          PublicationFileOperations.digest(stagedArtifact);
      sibling.writeFrom(stagedArtifact);
      if (!digest.equals(sibling.digest())) {
        throw new IOException("private publication sibling digest differs from staged artifact");
      }
      binding.reverifyDestination();
      boolean replace =
          disposition == WorkbookArtifactWriteDisposition.REPLACE_EXISTING
              && binding.destinationExisted();
      state =
          new PublicationCommitAttempted(
              !replace,
              binding.destinationExisted()
                  ? PublicationOutcome.DestinationState.PRESERVED
                  : PublicationOutcome.DestinationState.ABSENT);
      facts.attempting(path.toString());
      sibling.commit(replace);
      facts.returnedSuccessfully(path.toString());
      state = new PublicationCommitCompleted();
      if (!digest.equals(sibling.digest())) {
        throw new IOException(
            "published workbook digest differs from the verified staged artifact: " + path);
      }
      var published =
          new PublishedPublicationAttempt(
              new PublicationOutcome.Published(
                  path.toString(),
                  digest.sha256(),
                  digest.byteSize(),
                  verification,
                  new PublicationOutcome.DurabilityEvidence.FileSyncedDirectoryUnestablished()));
      facts.established(published.outcome());
      return published;
    } catch (IOException exception) {
      return failedAttempt(path, state, exception);
    }
  }

  private FailedPublicationAttempt failedAttempt(
      Path path, PublicationCommitState commitState, IOException exception) {
    FailedPublicationAttempt attempt =
        switch (commitState) {
          case PublicationCommitNotAttempted _ ->
              new FailedPublicationAttempt(new PublicationOutcome.NotAttempted(), exception);
          case PublicationCommitCompleted _ ->
              uncertainAttempt(
                  path, exception, PublicationOutcome.CommitObservation.RETURNED_SUCCESSFULLY);
          case PublicationCommitAttempted attempted -> {
            if (exception instanceof DestinationPublicationRefusedException refused) {
              yield new FailedPublicationAttempt(
                  new PublicationOutcome.NotPublished(
                      refused.collision()
                          ? PublicationOutcome.DestinationState.COLLISION_OBSERVED
                          : attempted.initialDestination()),
                  exception);
            }
            if (attempted.noClobber() && exception instanceof FileAlreadyExistsException) {
              yield new FailedPublicationAttempt(
                  new PublicationOutcome.NotPublished(
                      PublicationOutcome.DestinationState.COLLISION_OBSERVED),
                  exception);
            }
            yield uncertainAttempt(
                path, exception, PublicationOutcome.CommitObservation.NOT_ESTABLISHED);
          }
        };
    facts.established(attempt.outcome());
    return attempt;
  }

  private PublishedPublicationAttempt publishedAttempt(
      RequestPathBinding binding,
      PublicationFileOperations.ArtifactDigest stagedDigest,
      PublicationOutcome.StagedArtifactVerification stagedArtifactVerification)
      throws IOException {
    PublicationFileOperations.ArtifactDigest publishedDigest =
        PublicationFileOperations.digest(binding.openPublishedReadChannel());
    if (!publishedDigest.equals(stagedDigest)) {
      throw new IOException(
          "published workbook digest differs from the verified staged artifact: "
              + binding.resolvedPath());
    }
    PublicationOutcome.DurabilityEvidence durability =
        PublicationFileOperations.forcePublishedArtifact(
            binding, fileForcer, PublicationFileOperations::forceDirectory);
    return new PublishedPublicationAttempt(
        new PublicationOutcome.Published(
            binding.resolvedPath().toString(),
            stagedDigest.sha256(),
            stagedDigest.byteSize(),
            stagedArtifactVerification,
            durability));
  }

  private static FailedPublicationAttempt uncertainAttempt(
      Path path, IOException exception, PublicationOutcome.CommitObservation observation) {
    return new FailedPublicationAttempt(
        new PublicationOutcome.Uncertain(
            path.toString(),
            PublicationOutcome.Recovery.INSPECT_DESTINATION_DO_NOT_RETRY,
            observation),
        exception);
  }

  private static Path nextSiblingName() {
    return Path.of(".gridgrind-publish-" + UUID.randomUUID() + ".xlsx");
  }

  private static void copySibling(Path stagedArtifact, RequestPathBinding binding, Path siblingName)
      throws IOException {
    PublicationFileOperations.copyAndForce(
        stagedArtifact,
        binding.openSiblingChannel(
            siblingName,
            java.util.Set.of(
                StandardOpenOption.CREATE_NEW,
                StandardOpenOption.WRITE,
                LinkOption.NOFOLLOW_LINKS)));
  }

  static void commitAtomically(
      Path source, Path destination, WorkbookArtifactWriteDisposition disposition)
      throws IOException {
    try {
      if (disposition == WorkbookArtifactWriteDisposition.CREATE_NEW) {
        Files.createLink(destination, source);
        return;
      }
      Files.move(
          source, destination, StandardCopyOption.ATOMIC_MOVE, StandardCopyOption.REPLACE_EXISTING);
    } catch (FileAlreadyExistsException collision) {
      throw new DestinationPublicationRefusedException(
          "filesystem refused workbook publication: " + destination, true, collision);
    } catch (AccessDeniedException refusal) {
      throw new DestinationPublicationRefusedException(
          "filesystem refused workbook publication: " + destination, false, refusal);
    } catch (FileSystemException failure) {
      if (definiteRenameRefusal(failure)) {
        throw new DestinationPublicationRefusedException(
            "filesystem refused workbook publication: " + destination, false, failure);
      }
      throw failure;
    }
  }

  static boolean definiteRenameRefusal(FileSystemException failure) {
    if (failure instanceof AccessDeniedException || failure instanceof FileAlreadyExistsException) {
      return true;
    }
    String reason = failure.getReason();
    return "Operation not permitted".equals(reason)
        || "Device or resource busy".equals(reason)
        || "File exists".equals(reason);
  }

  private static void requireQualifiedNoClobberProvider(Path source) throws IOException {
    String type = Files.getFileStore(source).type().toLowerCase(java.util.Locale.ROOT);
    String provider = source.getFileSystem().provider().getClass().getName();
    if (!java.util.Set.of(
                "sun.nio.fs.LinuxFileSystemProvider", "sun.nio.fs.MacOSXFileSystemProvider")
            .contains(provider)
        || !source
            .getFileSystem()
            .provider()
            .equals(java.nio.file.FileSystems.getDefault().provider())
        || !java.util.Set.of("apfs", "ext4", "xfs", "overlay", "overlayfs", "tmpfs", "fakeowner")
            .contains(type)) {
      throw new AtomicMoveNotSupportedException(
          source.toString(),
          null,
          "atomic no-clobber publication is not qualified for this filesystem provider");
    }
  }

  private void cleanupSibling(RequestPathBinding binding, Path siblingName) {
    try {
      binding.deleteSibling(siblingName);
    } catch (NoSuchFileException ignored) {
      // Replacement publication transferred the sibling entry.
    } catch (IOException failure) {
      facts.cleanupFailed(failure);
    }
  }

  /** One atomic commit seam for deterministic publication-failure injection. */
  @FunctionalInterface
  interface PublicationCommitter {
    /** Commits one private sibling to its final destination. */
    void commit(Path source, Path destination, WorkbookArtifactWriteDisposition disposition)
        throws IOException;
  }

  /** One private-sibling writer seam for deterministic interrupted-copy testing. */
  @FunctionalInterface
  interface SiblingWriter {
    /** Copies a complete staged artifact into one private sibling entry. */
    void write(Path stagedArtifact, RequestPathBinding binding, Path siblingName)
        throws IOException;
  }
}

/** Exact publication state known at a caught I/O boundary. */
sealed interface PublicationCommitState
    permits PublicationCommitNotAttempted, PublicationCommitAttempted, PublicationCommitCompleted {}

/** The final mutation primitive was not invoked. */
record PublicationCommitNotAttempted() implements PublicationCommitState {}

/** One private sibling was handed to the commit primitive. */
record PublicationCommitAttempted(
    boolean noClobber, PublicationOutcome.DestinationState initialDestination)
    implements PublicationCommitState {}

/** The commit returned normally but final verification did not establish publication. */
record PublicationCommitCompleted() implements PublicationCommitState {}

/** Internal outcome preserving the precise publication fact plus any primary I/O failure. */
sealed interface PublicationAttempt permits PublishedPublicationAttempt, FailedPublicationAttempt {}

/** Publication completed and final bytes were verified. */
record PublishedPublicationAttempt(PublicationOutcome.Published outcome)
    implements PublicationAttempt {
  PublishedPublicationAttempt {
    Objects.requireNonNull(outcome, "outcome must not be null");
  }
}

/** Publication did not complete or cannot be proven after a checked I/O failure. */
record FailedPublicationAttempt(PublicationOutcome outcome, IOException failure)
    implements PublicationAttempt {
  FailedPublicationAttempt {
    if (!(outcome instanceof PublicationOutcome.NotAttempted)
        && !(outcome instanceof PublicationOutcome.NotPublished)
        && !(outcome instanceof PublicationOutcome.Uncertain)) {
      throw new IllegalArgumentException(
          "failure outcome must be NOT_ATTEMPTED, NOT_PUBLISHED or UNCERTAIN");
    }
    Objects.requireNonNull(failure, "failure must not be null");
  }
}
