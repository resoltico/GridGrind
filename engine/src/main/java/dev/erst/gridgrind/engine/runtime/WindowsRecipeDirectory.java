package dev.erst.gridgrind.engine.runtime;

import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.CREATE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.DELETE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.DIRECTORY;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.OPEN;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.ORDINARY_FILE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.SHARE_READ;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.TRAVERSE;
import static dev.erst.gridgrind.engine.runtime.WindowsFileCalls.WRITE;

import java.io.IOException;
import java.io.InputStream;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.FileSystemException;
import java.nio.file.Path;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.UUID;

/** Owns one held NTFS stage and remembers the identities it may delete on failure. */
final class WindowsRecipeDirectory implements AutoCloseable {
  private final WindowsFileCalls.Handle stage;
  private final Directory contents = new Directory();
  private boolean renameAttempted;

  WindowsRecipeDirectory(WindowsFileCalls.Handle parent) throws IOException {
    stage = open(parent, ".gridgrind-recipe-stage-" + UUID.randomUUID(), DIRECTORY, CREATE);
  }

  void write(String relativePath, InputStream input) throws IOException {
    WindowsWorkbookPath.validateSpelling(relativePath);
    Path path = Path.of(relativePath);
    if (path.getRoot() != null || path.toString().isEmpty()) {
      throw new UnsafePathAccessException("Recipe assets require a relative NTFS path");
    }
    for (Path component : path) {
      if (".".equals(component.toString()) || "..".equals(component.toString())) {
        throw new UnsafePathAccessException("Recipe assets require exact NTFS entry names");
      }
    }
    contents.write(stage, path, input);
  }

  void publish(WindowsFileCalls.Handle parent, String name) throws IOException {
    renameAttempted = true;
    try {
      stage.publish(parent, name, false);
    } catch (DestinationPublicationRefusedException refusal) {
      renameAttempted = false;
      if (refusal.collision()) {
        var collision = new FileAlreadyExistsException(name);
        collision.initCause(refusal);
        throw collision;
      }
      var failure = new FileSystemException(name, null, refusal.getMessage());
      failure.initCause(refusal);
      throw failure;
    } catch (FileAlreadyExistsException collision) {
      renameAttempted = false;
      throw collision;
    }
  }

  @Override
  public void close() throws IOException {
    try (stage) {
      // Do not remove a directory whose rename may already have taken effect.
      if (!renameAttempted) {
        contents.remove(stage);
        stage.deleteOnClose();
      }
    }
  }

  private static WindowsFileCalls.Handle open(
      WindowsFileCalls.Handle parent, String name, int kind, int disposition) throws IOException {
    int access = DELETE | (kind == DIRECTORY ? TRAVERSE : 0);
    if (disposition == CREATE) {
      access |= WRITE;
    }
    return WindowsFileCalls.open(parent, name, access, SHARE_READ, disposition, kind);
  }

  private static void requireIdentity(
      WindowsFileCalls.Handle handle, RequestPathTopology.Identity expected) throws IOException {
    if (!expected.equals(handle.identity())) {
      throw new UnsafePathAccessException("Recipe stage entry changed before use");
    }
  }

  private record ChildDirectory(RequestPathTopology.Identity identity, Directory contents) {}

  /** Tracks the entries created by one synchronous publication call. */
  @SuppressWarnings("PMD.UseConcurrentHashMap") // The directory tree never leaves the staging call.
  private static final class Directory {
    private final Map<String, RequestPathTopology.Identity> files = new LinkedHashMap<>();
    private final Map<String, ChildDirectory> directories = new LinkedHashMap<>();

    void write(WindowsFileCalls.Handle parent, Path path, InputStream input) throws IOException {
      String name = path.getName(0).toString();
      int count = path.getNameCount();
      if (count == 1) {
        try (WindowsFileCalls.Handle child = open(parent, name, ORDINARY_FILE, CREATE)) {
          files.put(name, child.identity());
          child.writeFrom(input);
        }
        return;
      }
      ChildDirectory existing = directories.get(name);
      try (WindowsFileCalls.Handle child =
          open(parent, name, DIRECTORY, existing == null ? CREATE : OPEN)) {
        ChildDirectory directory = existing;
        if (directory == null) {
          directory = new ChildDirectory(child.identity(), new Directory());
          directories.put(name, directory);
        } else {
          requireIdentity(child, directory.identity());
        }
        directory.contents().write(child, path.subpath(1, count), input);
      }
    }

    void remove(WindowsFileCalls.Handle parent) throws IOException {
      for (var entry : files.entrySet()) {
        try (WindowsFileCalls.Handle child = open(parent, entry.getKey(), ORDINARY_FILE, OPEN)) {
          requireIdentity(child, entry.getValue());
          child.deleteOnClose();
        }
      }
      for (var entry : directories.entrySet()) {
        try (WindowsFileCalls.Handle child = open(parent, entry.getKey(), DIRECTORY, OPEN)) {
          ChildDirectory directory = entry.getValue();
          requireIdentity(child, directory.identity());
          directory.contents().remove(child);
          child.deleteOnClose();
        }
      }
    }
  }
}
