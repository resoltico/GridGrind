package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.problem.RequestWarning;
import dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookArtifactWriteDisposition;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;

/**
 * Request-scoped capability for every request-owned filesystem path.
 *
 * <p>Read inputs are copied through no-follow bindings into executor-private temporary files during
 * phase-four preflight. A persistence target retains its verified parent binding until the staged
 * artifact is committed. The original request path is never reopened after preflight.
 */
final class RequestPathAccess implements AutoCloseable {
  private final PublicationFacts publicationFacts;
  private final InputSnapshots snapshots;
  private final Path executionRoot;
  private final RequestPathIdentity pathIdentity;
  private final TempFileFactory tempFileFactory;
  private final ExecutionGrant executionGrant;

  // One request owns this capability on one execution thread; insertion order is
  // response-deterministic.
  @SuppressWarnings("PMD.UseConcurrentHashMap")
  private final Map<Path, MaterializedRead> materializedReads = new LinkedHashMap<>();

  private final List<Path> ownedMaterializations = new ArrayList<>();

  // One request owns this capability on one execution thread; insertion order is
  // response-deterministic.
  @SuppressWarnings("PMD.UseConcurrentHashMap")
  private final Map<PathWarningKey, RequestWarning> absolutePathWarnings = new LinkedHashMap<>();

  private Optional<RequestPathBinding> outputBinding = Optional.empty();
  private Optional<WindowsWorkbookPath> windowsOutput = Optional.empty();
  private Optional<String> outputPath = Optional.empty();

  RequestPathAccess(
      Path executionRoot, TempFileFactory tempFileFactory, ExecutionGrant executionGrant) {
    this(executionRoot, tempFileFactory, executionGrant, new InputSnapshots(executionGrant));
  }

  RequestPathAccess(
      Path executionRoot,
      TempFileFactory tempFileFactory,
      ExecutionGrant executionGrant,
      InputSnapshots snapshots) {
    this(executionRoot, tempFileFactory, executionGrant, snapshots, new PublicationFacts());
  }

  RequestPathAccess(
      Path executionRoot,
      TempFileFactory tempFileFactory,
      ExecutionGrant executionGrant,
      InputSnapshots snapshots,
      PublicationFacts publicationFacts) {
    this.publicationFacts = Objects.requireNonNull(publicationFacts);
    this.snapshots = Objects.requireNonNull(snapshots);
    this.executionRoot =
        Objects.requireNonNull(executionRoot, "executionRoot must not be null")
            .toAbsolutePath()
            .normalize();
    this.pathIdentity = new RequestPathIdentity(this.executionRoot);
    this.tempFileFactory =
        Objects.requireNonNull(tempFileFactory, "tempFileFactory must not be null");
    this.executionGrant = Objects.requireNonNull(executionGrant, "executionGrant must not be null");
  }

  /** Returns a private materialization of one verified request-owned input file. */
  Path materializeRead(String rawPath, String pathRole, String prefix, String suffix)
      throws IOException {
    return materialize(rawPath, pathRole, prefix, suffix, Optional.empty());
  }

  /** Adds an explicit consumer bound while keeping one host-charged immutable snapshot. */
  Path materializeReadWithin(
      String rawPath, String pathRole, String prefix, String suffix, InputSnapshotLimit limit)
      throws IOException {
    return materialize(
        rawPath, pathRole, prefix, suffix, Optional.of(Objects.requireNonNull(limit)));
  }

  private Path materialize(
      String rawPath,
      String pathRole,
      String prefix,
      String suffix,
      Optional<InputSnapshotLimit> limit)
      throws IOException {
    Objects.requireNonNull(rawPath, "rawPath must not be null");
    Objects.requireNonNull(pathRole, "pathRole must not be null");
    Objects.requireNonNull(prefix, "prefix must not be null");
    Objects.requireNonNull(suffix, "suffix must not be null");
    Path identity = pathIdentity.resolve(rawPath);
    requireReadAuthority(identity, pathRole);
    recordAbsolutePathWarning(rawPath, pathRole, identity);
    MaterializedRead existing = materializedReads.get(identity);
    if (existing != null) {
      limit.ifPresent(bound -> bound.require(existing.byteSize()));
      verifySnapshot(identity, pathRole, existing.sha256());
      return existing.materializedPath();
    }
    snapshots.requireAcquisitionAvailable();

    if (WindowsWorkbookPath.applies(executionRoot)) {
      try (WindowsWorkbookPath binding = WindowsWorkbookPath.bind(executionRoot, identity, false)) {
        binding.requireRootIdentity(pathIdentity.rootIdentity());
        if ("source".equals(pathRole)
            && binding.leafIdentity().filter(RequestPathTopology.Identity::directory).isPresent()) {
          throw new SourcePathIsDirectoryException(rawPath);
        }
        return copyMaterialization(
            identity, identity, pathRole, prefix, suffix, limit, binding::openInput);
      }
    }
    try (RequestPathBinding binding =
        RequestPathBinding.bindExistingRead(identity.toString(), executionRoot)) {
      binding.requireRootIdentity(pathIdentity.rootIdentity());
      pathIdentity.verifyRoot();
      if (Files.isDirectory(binding.resolvedPath(), java.nio.file.LinkOption.NOFOLLOW_LINKS)
          && "source".equals(pathRole)) {
        throw new SourcePathIsDirectoryException(rawPath);
      }
      requireReadAuthority(binding.resolvedPath(), pathRole);
      recordAbsolutePathWarning(rawPath, pathRole, binding.resolvedPath());
      return copyMaterialization(
          identity,
          binding.resolvedPath(),
          pathRole,
          prefix,
          suffix,
          limit,
          binding::openInputStream);
    }
  }

  private Path copyMaterialization(
      Path identity,
      Path resolvedPath,
      String pathRole,
      String prefix,
      String suffix,
      Optional<InputSnapshotLimit> limit,
      InputOpener opener)
      throws IOException {
    Path materialized = tempFileFactory.createTempFile(prefix, suffix);
    boolean completed = false;
    try {
      try (InputStream input = opener.open();
          OutputStream output = Files.newOutputStream(materialized)) {
        if (limit.isPresent()) {
          snapshots.copyWithin(input, output, limit.orElseThrow(), resolvedPath.toString());
        } else {
          snapshots.copy(input, output, resolvedPath.toString());
        }
      }
      materializedReads.put(
          identity,
          new MaterializedRead(
              pathRole,
              resolvedPath,
              materialized,
              Files.size(materialized),
              RequestPathDigest.sha256(materialized)));
      ownedMaterializations.add(materialized);
      completed = true;
      verifySnapshot(identity, pathRole, materializedReads.get(identity).sha256());
      return materialized;
    } finally {
      if (!completed) {
        deleteQuietly(materialized);
      }
    }
  }

  private void verifySnapshot(Path identity, String role, String sha256) throws IOException {
    for (var resource : executionGrant.readableResources()) {
      if (resource instanceof ExecutionGrant.ReadAuthority.File file
          && pathIdentity.matchesGrant(file.path(), identity)
          && file.expectedSnapshotSha256()
              .filter(expected -> !expected.equals(sha256))
              .isPresent()) {
        throw new SnapshotDigestMismatchException(role);
      }
    }
    if ("source".equals(role)
        && executionGrant.publicationAuthority()
            instanceof ExecutionGrant.PublicationAuthority.OverwriteSource overwrite
        && overwrite
            .expectedDestinationSha256()
            .filter(expected -> !expected.equals(sha256))
            .isPresent()) {
      throw new DestinationPreconditionException(
          "The retained source does not match the host's destination SHA-256.");
    }
  }

  private Optional<String> expectedDestinationSha256() {
    return switch (executionGrant.publicationAuthority()) {
      case ExecutionGrant.PublicationAuthority.None _ -> Optional.empty();
      case ExecutionGrant.PublicationAuthority.SaveAs save -> save.expectedDestinationSha256();
      case ExecutionGrant.PublicationAuthority.OverwriteSource overwrite ->
          overwrite.expectedDestinationSha256();
    };
  }

  /**
   * Binds the sole persistence target during phase-four preflight without creating or writing it.
   */
  @SuppressWarnings("PMD.CloseResource")
  // The verified binding transfers to outputBinding and closes with this invocation capability.
  void prepareOutput(String rawPath, String pathRole, WorkbookArtifactWriteDisposition disposition)
      throws IOException {
    Objects.requireNonNull(rawPath, "rawPath must not be null");
    Objects.requireNonNull(pathRole, "pathRole must not be null");
    Objects.requireNonNull(disposition, "disposition must not be null");
    if (outputBinding.isPresent() || windowsOutput.isPresent()) {
      if (!outputPath.orElseThrow().equals(rawPath)) {
        throw new IllegalStateException("one request may prepare only one persistence target");
      }
      return;
    }
    Path resolved = pathIdentity.resolve(rawPath);
    if (WindowsWorkbookPath.applies(executionRoot)) {
      prepareWindowsOutput(rawPath, pathRole, disposition, resolved);
      return;
    }
    RequestPathBinding binding =
        RequestPathBinding.bindWriteTarget(resolved.toString(), executionRoot);
    try {
      binding.requireRootIdentity(pathIdentity.rootIdentity());
      pathIdentity.verifyRoot();
    } catch (IOException | RuntimeException failure) {
      try {
        binding.close();
      } catch (IOException cleanup) {
        failure.addSuppressed(cleanup);
      }
      throw failure;
    }
    recordAbsolutePathWarning(rawPath, pathRole, binding.resolvedPath());
    if (binding.hasExistingLeaf()
        && Files.isDirectory(binding.resolvedPath(), java.nio.file.LinkOption.NOFOLLOW_LINKS)) {
      binding.close();
      throw new OutputPathIsDirectoryException(rawPath);
    }
    if (disposition == WorkbookArtifactWriteDisposition.CREATE_NEW && binding.hasExistingLeaf()) {
      binding.close();
      throw new OutputPathAlreadyExistsException(rawPath);
    }
    if (disposition == WorkbookArtifactWriteDisposition.REPLACE_EXISTING
        && !binding.hasExistingLeaf()) {
      binding.close();
      throw new DestinationPreconditionException(
          "Replacement requires an existing workbook destination.");
    }
    outputBinding = Optional.of(binding);
    outputPath = Optional.of(rawPath);
  }

  @SuppressWarnings({"PMD.CloseResource", "PMD.ExceptionAsFlowControl"})
  // The invocation owns the retained output binding. Refused bindings close here.
  private void prepareWindowsOutput(
      String rawPath, String pathRole, WorkbookArtifactWriteDisposition disposition, Path resolved)
      throws IOException {
    WindowsWorkbookPath binding = WindowsWorkbookPath.bind(executionRoot, resolved, true);
    try {
      binding.requireRootIdentity(pathIdentity.rootIdentity());
      var leaf = binding.leafIdentity();
      if (leaf.filter(RequestPathTopology.Identity::directory).isPresent()) {
        throw new OutputPathIsDirectoryException(rawPath);
      }
      if (disposition == WorkbookArtifactWriteDisposition.CREATE_NEW && leaf.isPresent()) {
        throw new OutputPathAlreadyExistsException(rawPath);
      }
      if (disposition == WorkbookArtifactWriteDisposition.REPLACE_EXISTING && leaf.isEmpty()) {
        throw new DestinationPreconditionException(
            "Replacement requires an existing workbook destination.");
      }
      binding.retainDestination(leaf);
      recordAbsolutePathWarning(rawPath, pathRole, resolved);
      windowsOutput = Optional.of(binding);
      outputPath = Optional.of(rawPath);
    } catch (IOException | RuntimeException failure) {
      try {
        binding.close();
      } catch (IOException cleanup) {
        failure.addSuppressed(cleanup);
      }
      throw failure;
    }
  }

  /** Publishes one verified staged workbook through the phase-four-bound persistence parent. */
  PublicationOutcome.Published publishOutput(
      Path stagedFile,
      WorkbookArtifactWriteDisposition disposition,
      PublicationOutcome.StagedArtifactVerification stagedArtifactVerification)
      throws IOException {
    Objects.requireNonNull(stagedFile, "stagedFile must not be null");
    Objects.requireNonNull(disposition, "disposition must not be null");
    Objects.requireNonNull(
        stagedArtifactVerification, "stagedArtifactVerification must not be null");
    var publication = new RequestPathPublication(publicationFacts);
    PublicationAttempt attempt =
        windowsOutput.isPresent()
            ? publication.publish(
                windowsOutput.orElseThrow(),
                stagedFile,
                disposition,
                expectedDestinationSha256(),
                stagedArtifactVerification)
            : publication.publish(
                outputBinding.orElseThrow(() ->
                    new IllegalStateException(
                        "a persistence write requires a phase-four-bound output target")),
                stagedFile,
                disposition,
                expectedDestinationSha256(),
                stagedArtifactVerification);
    return switch (attempt) {
      case PublishedPublicationAttempt published -> published.outcome();
      case FailedPublicationAttempt failed ->
          throw new WorkbookPublicationException(failed.outcome(), failed.failure());
    };
  }

  /**
   * Returns the normalized execution-root path used only for report context and internal staging.
   */
  Path executionRoot() {
    return executionRoot;
  }

  /** Returns the prepared report path for the persistence target. */
  Path outputPath() {
    if (windowsOutput.isPresent()) return windowsOutput.orElseThrow().resolvedPath();
    return outputBinding
        .orElseThrow(() -> new IllegalStateException("no persistence target was prepared"))
        .resolvedPath();
  }

  RequestPathIdentity pathIdentity() {
    return pathIdentity;
  }

  List<RequestWarning> warnings() {
    return List.copyOf(absolutePathWarnings.values());
  }

  /** Returns immutable identities for every private input copy retained by this request. */
  List<MaterializedReadIdentity> materializedReadIdentities() {
    return materializedReads.values().stream()
        .map(read ->
            new MaterializedReadIdentity(
                read.role(), read.resolvedPath().toString(), read.byteSize(), read.sha256()))
        .toList();
  }

  /** Returns the private immutable materialization previously bound for this exact request path. */
  Path materializedReadPath(String rawPath) {
    Objects.requireNonNull(rawPath, "rawPath must not be null");
    MaterializedRead materializedRead =
        materializedReads.get(pathIdentity.previouslyResolved(rawPath));
    if (materializedRead == null) {
      throw new IllegalStateException(
          "request path was not materialized during admission: " + rawPath);
    }
    return materializedRead.materializedPath();
  }

  @Override
  public void close() throws IOException {
    List<Cleanup> cleanups = new ArrayList<>(ownedMaterializations.size() + 1);
    outputBinding.ifPresent(binding -> cleanups.add(binding::close));
    windowsOutput.ifPresent(binding -> cleanups.add(binding::close));
    for (int index = ownedMaterializations.size() - 1; index >= 0; index--) {
      Path materialization = ownedMaterializations.get(index);
      cleanups.add(() -> Files.deleteIfExists(materialization));
    }
    closeAll(cleanups);
  }

  static void closeAll(List<Cleanup> cleanups) throws IOException {
    IOException failure = null;
    for (Cleanup cleanup : cleanups) {
      try {
        cleanup.close();
      } catch (IOException exception) {
        if (failure == null) {
          failure = exception;
        } else {
          failure.addSuppressed(exception);
        }
      }
    }
    if (failure != null) {
      throw failure;
    }
  }

  private static void deleteQuietly(Path path) {
    try {
      Files.deleteIfExists(path);
    } catch (IOException ignored) {
      // A failed preflight must not mask its primary diagnostic with private-temp cleanup noise.
    }
  }

  private void recordAbsolutePathWarning(String rawPath, String pathRole, Path normalizedPath) {
    if (!Path.of(rawPath).isAbsolute()) {
      return;
    }
    PathWarningKey key = new PathWarningKey(normalizedPath, pathRole);
    absolutePathWarnings.putIfAbsent(
        key, RequestWarning.nonPortableAbsolutePath(normalizedPath.toString(), pathRole));
  }

  private void requireReadAuthority(Path resolvedPath, String pathRole) {
    boolean allowed =
        executionGrant.readableResources().stream()
            .filter(ExecutionGrant.ReadAuthority.File.class::isInstance)
            .map(ExecutionGrant.ReadAuthority.File.class::cast)
            .anyMatch(resource -> pathIdentity.matchesGrant(resource.path(), resolvedPath));
    if (!allowed) {
      throw new ExecutionAuthorityDeniedException(
          "host grant does not permit reading "
              + pathRole
              + ": request path "
              + resolvedPath
              + "; grant paths "
              + GrantPathDescriptions.readable(executionGrant));
    }
  }

  private record PathWarningKey(Path path, String pathRole) {
    private PathWarningKey {
      Objects.requireNonNull(path, "path must not be null");
      Objects.requireNonNull(pathRole, "pathRole must not be null");
    }
  }

  private record MaterializedRead(
      String role, Path resolvedPath, Path materializedPath, long byteSize, String sha256) {}

  record MaterializedReadIdentity(String role, String path, long byteSize, String sha256) {}

  /** Provides the already bound stream for creating an immutable snapshot. */
  @FunctionalInterface
  private interface InputOpener {
    /** Opens the retained request input. */
    InputStream open() throws IOException;
  }

  /**
   * Closes or deletes one request-private resource while retaining checked I/O failure semantics.
   */
  @FunctionalInterface
  interface Cleanup {
    /** Releases this resource. */
    void close() throws IOException;
  }
}
