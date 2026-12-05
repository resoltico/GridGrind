package dev.erst.gridgrind.engine.runtime;

import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.CREATE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.DELETE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.DIRECTORY;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.OPEN;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.ORDINARY_FILE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.READ;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.SHARE_READ;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.SHARE_READ_WRITE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.TRAVERSE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.WRITE;

import java.io.IOException;
import java.io.InputStream;
import java.lang.foreign.Arena;
import java.lang.foreign.MemorySegment;
import java.nio.file.FileSystems;
import java.nio.file.Files;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.Objects;
import java.util.Optional;
import java.util.UUID;

/** Retains the qualified NTFS parent chain while reading or publishing a workbook. */
final class WindowsWorkbookPath implements AutoCloseable {
  private static final int BUFFER_BYTES = 64 * 1024;
  private final List<WindowsFileCalls.Handle> directories = new ArrayList<>();
  private final Path path;
  private final RequestPathTopology.Identity rootIdentity;
  private Optional<RequestPathTopology.Identity> destination = Optional.empty();

  private WindowsWorkbookPath(
      Path path, List<WindowsFileCalls.Handle> handles, RequestPathTopology.Identity rootIdentity) {
    this.path = path;
    this.directories.addAll(handles);
    this.rootIdentity = rootIdentity;
  }

  static boolean applies(Path root) {
    return System.getProperty("os.name").startsWith("Windows")
        && root.getFileSystem().equals(FileSystems.getDefault());
  }

  static Path resolve(String rawPath, Path root) throws IOException {
    validateSpelling(rawPath);
    Path supplied = root.getFileSystem().getPath(rawPath);
    if (!supplied.isAbsolute() && supplied.getRoot() != null) {
      throw new UnsafePathAccessException("drive-relative workbook paths are not supported");
    }
    Path path = (supplied.isAbsolute() ? supplied : root.resolve(supplied)).normalize();
    if (path.equals(root) || !path.startsWith(root)) {
      throw new RequestPathEscapeException(
          "path must name an entry beneath the exact execution root: " + rawPath);
    }
    Path prefix =
        root.getNameCount() == 0
            ? path.getRoot()
            : path.getRoot().resolve(path.subpath(0, root.getNameCount()));
    if (!root.toString().equals(prefix.toString())) {
      throw new RequestPathEscapeException(
          "path must use the exact execution-root spelling: " + rawPath);
    }
    return path;
  }

  static void validateSpelling(String rawPath) throws IOException {
    String value = rawPath.replace('/', '\\');
    if (value.startsWith("\\")) {
      throw new UnsafePathAccessException(
          "UNC, device, and root-relative workbook paths are not supported");
    }
    String relative = value.matches("^[A-Za-z]:\\\\.*") ? value.substring(3) : value;
    for (String part : relative.split("\\\\", -1)) {
      if (part.isEmpty() || ".".equals(part) || "..".equals(part)) {
        continue;
      }
      String upper = part.toUpperCase(Locale.ROOT);
      String stem = upper.split("\\.", 2)[0].stripTrailing();
      if (part.length() > 255
          || part.indexOf(':') >= 0
          || part.indexOf('~') >= 0
          || part.endsWith(".")
          || part.endsWith(" ")
          || stem.matches("CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]")) {
        throw new UnsafePathAccessException("unsupported NTFS entry spelling: " + part);
      }
    }
  }

  static RequestPathTopology.Identity rootIdentity(Path root) throws IOException {
    try (WindowsWorkbookPath binding = bind(root, root.resolve(".gridgrind-unused"), false)) {
      return binding.rootIdentity;
    }
  }

  @SuppressWarnings({"PMD.CloseResource", "PMD.ExceptionAsFlowControl"})
  // The binding takes ownership on success. A partial descriptor chain closes in reverse order.
  static WindowsWorkbookPath bind(Path root, Path path, boolean createParents) throws IOException {
    if (java.lang.foreign.ValueLayout.ADDRESS.byteSize() != 8) {
      throw new UnsafePathAccessException("NTFS workbook access requires a 64-bit Windows process");
    }
    if (!WindowsWorkbookPath.class.getModule().isNativeAccessEnabled()) {
      throw new UnsafePathAccessException(
          "NTFS workbook access requires native access for the engine module");
    }
    validateSpelling(root.toString());
    validateSpelling(path.toString());
    Path drive = root.getRoot();
    if (drive == null || !drive.toString().matches("[A-Za-z]:\\\\")) {
      throw new UnsafePathAccessException(
          "NTFS workbook access requires a drive-letter execution root");
    }
    Path parent = Objects.requireNonNull(path.getParent());
    var handles = new ArrayList<WindowsFileCalls.Handle>();
    try {
      handles.add(WindowsFileCalls.drive(drive.toString()));
      WindowsFileCalls.Handle previous = handles.getFirst();
      RequestPathTopology.Identity identity = previous.identity();
      for (int index = 0; index < parent.getNameCount(); index++) {
        String component = parent.getName(index).toString();
        WindowsFileCalls.Handle child;
        try {
          child =
              WindowsFileCalls.open(
                  previous, component, TRAVERSE, SHARE_READ_WRITE, OPEN, DIRECTORY);
        } catch (NoSuchFileException missing) {
          if (!createParents || index < root.getNameCount()) {
            throw missing;
          }
          child =
              WindowsFileCalls.open(
                  previous, component, TRAVERSE, SHARE_READ_WRITE, CREATE, DIRECTORY);
        }
        handles.add(child);
        previous = child;
        if (index + 1 == root.getNameCount()) {
          identity = child.identity();
        }
      }
      return new WindowsWorkbookPath(path, handles, identity);
    } catch (IOException | RuntimeException failure) {
      try {
        close(handles);
      } catch (IOException cleanup) {
        failure.addSuppressed(cleanup);
      }
      throw failure;
    }
  }

  void requireRootIdentity(RequestPathTopology.Identity expected) throws IOException {
    if (!rootIdentity.equals(expected)) {
      throw new UnsafePathAccessException("execution root changed after path admission");
    }
  }

  Path resolvedPath() {
    return path;
  }

  Optional<RequestPathTopology.Identity> leafIdentity() throws IOException {
    try (WindowsFileCalls.Handle leaf =
        WindowsFileCalls.open(parent(), name(), 0, SHARE_READ_WRITE, OPEN, 0)) {
      return Optional.of(leaf.identity());
    } catch (NoSuchFileException missing) {
      return Optional.empty();
    }
  }

  void retainDestination(Optional<RequestPathTopology.Identity> leaf) {
    destination = leaf;
  }

  void reverifyDestination() throws IOException {
    if (!destination.equals(leafIdentity())) {
      throw new UnsafePathAccessException("workbook destination changed after admission: " + path);
    }
  }

  boolean destinationExisted() {
    return destination.isPresent();
  }

  InputStream openInput() throws IOException {
    return openInput(name());
  }

  InputStream openInput(String leaf) throws IOException {
    validateSpelling(leaf);
    if (leaf.isEmpty()
        || ".".equals(leaf)
        || "..".equals(leaf)
        || leaf.indexOf('/') >= 0
        || leaf.indexOf('\\') >= 0) {
      throw new UnsafePathAccessException("an NTFS leaf must be a single stored name");
    }
    return input(
        WindowsFileCalls.open(parent(), leaf, READ, SHARE_READ, OPEN, ORDINARY_FILE), true);
  }

  Stage stage() throws IOException {
    return stage(".gridgrind-publish-", ".xlsx");
  }

  Stage stage(String prefix, String extension) throws IOException {
    String name = prefix + UUID.randomUUID() + extension;
    return new Stage(
        WindowsFileCalls.open(
            parent(), name, READ | WRITE | DELETE, SHARE_READ, CREATE, ORDINARY_FILE));
  }

  /** The exclusively created workbook sibling and its still-open write handle. */
  final class Stage implements AutoCloseable {
    private final WindowsFileCalls.Handle handle;
    private boolean committed;
    private boolean attempted;

    private Stage(WindowsFileCalls.Handle handle) {
      this.handle = handle;
    }

    void writeFrom(Path source) throws IOException {
      try (InputStream input = Files.newInputStream(source)) {
        writeFrom(input);
      }
    }

    void writeFrom(InputStream input) throws IOException {
      try (Arena arena = Arena.ofConfined()) {
        MemorySegment buffer = arena.allocate(BUFFER_BYTES);
        byte[] javaBytes = new byte[BUFFER_BYTES];
        int count = input.read(javaBytes);
        while (count >= 0) {
          MemorySegment.copy(MemorySegment.ofArray(javaBytes), 0, buffer, 0, count);
          handle.write(buffer, count);
          count = input.read(javaBytes);
        }
        handle.flush();
      }
    }

    PublicationFileOperations.ArtifactDigest digest() throws IOException {
      handle.rewind();
      try (InputStream input = input(handle, false)) {
        return PublicationFileOperations.digest(input, java.security.MessageDigest::getInstance);
      }
    }

    void commit(boolean replace) throws IOException {
      attempted = true;
      try {
        handle.publish(parent(), name(), replace);
        committed = true;
      } catch (java.nio.file.FileAlreadyExistsException collision) {
        attempted = false;
        throw collision;
      }
    }

    @Override
    public void close() throws IOException {
      try (handle) {
        // An ambiguous return is never followed by deleting the possibly published object.
        if (!attempted && !committed) {
          handle.deleteOnClose();
        }
      }
    }
  }

  private static InputStream input(WindowsFileCalls.Handle handle, boolean ownsHandle) {
    return new InputStream() {
      @Override
      public int read() throws IOException {
        byte[] value = new byte[1];
        return read(value, 0, 1) == -1 ? -1 : Byte.toUnsignedInt(value[0]);
      }

      @Override
      public int read(byte[] bytes, int offset, int count) throws IOException {
        Objects.checkFromIndexSize(offset, count, bytes.length);
        if (count == 0) {
          return 0;
        }
        try (Arena arena = Arena.ofConfined()) {
          int requested = Math.min(count, BUFFER_BYTES);
          MemorySegment buffer = arena.allocate(requested);
          int read = handle.read(buffer, requested);
          if (read == 0) {
            return -1;
          }
          MemorySegment.copy(buffer, 0, MemorySegment.ofArray(bytes), offset, read);
          return read;
        }
      }

      @Override
      public void close() throws IOException {
        if (ownsHandle) {
          handle.close();
        }
      }
    };
  }

  private WindowsFileCalls.Handle parent() {
    return directories.getLast();
  }

  private String name() {
    return path.getFileName().toString();
  }

  @Override
  public void close() throws IOException {
    close(directories);
  }

  private static void close(List<WindowsFileCalls.Handle> handles) throws IOException {
    List<RequestPathAccess.Cleanup> cleanups =
        handles.reversed().stream()
            .<RequestPathAccess.Cleanup>map(handle -> handle::close)
            .toList();
    RequestPathAccess.closeAll(cleanups);
  }
}
