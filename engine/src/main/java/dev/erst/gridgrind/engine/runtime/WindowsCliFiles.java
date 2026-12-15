package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;
import java.io.InputStream;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.Path;
import java.util.Objects;

/** Host-only NTFS capabilities shared by workbook execution and the command-line adapter. */
public final class WindowsCliFiles {
  private WindowsCliFiles() {}

  /** Reports whether the path needs the native NTFS host adapter. */
  public static boolean applies(Path path) {
    return WindowsWorkbookPath.applies(path);
  }

  /**
   * Creates a fully written response beneath an existing parent without replacing the destination.
   */
  public static void publishResponse(Path target, InputStream payload) throws IOException {
    WindowsWorkbookPath.validateSpelling(target.toString());
    Path absolute = target.toAbsolutePath().normalize();
    WindowsFileCalls.requireCreatableName(absolute.getFileName().toString());
    Path drive = Objects.requireNonNull(absolute.getRoot());
    try (WindowsWorkbookPath binding = WindowsWorkbookPath.bind(drive, absolute, false);
        WindowsWorkbookPath.Stage staged = binding.stage(".gridgrind-response-", ".tmp")) {
      staged.writeFrom(payload);
      staged.commit(false);
    } catch (DestinationPublicationRefusedException refusal) {
      if (!refusal.collision()) throw refusal;
      var collision = new FileAlreadyExistsException(absolute.toString());
      collision.initCause(refusal);
      throw collision;
    }
  }

  /** Publishes one fully prepared tree beneath an existing local NTFS parent. */
  public static Path publishDirectory(Path target, DirectoryContents contents) throws IOException {
    Path absolute = target.toAbsolutePath().normalize();
    Path drive = Objects.requireNonNull(absolute.getRoot());
    try {
      WindowsWorkbookPath.validateSpelling(target.toString());
      WindowsFileCalls.requireCreatableName(absolute.getFileName().toString());
      try (WindowsWorkbookPath binding = WindowsWorkbookPath.bind(drive, absolute, false);
          WindowsRecipeDirectory staged = new WindowsRecipeDirectory(binding.parent())) {
        contents.write(staged::write);
        staged.publish(binding.parent(), absolute.getFileName().toString());
      }
    } catch (UnsafePathAccessException exception) {
      var refusal =
          new AtomicMoveNotSupportedException(null, absolute.toString(), exception.getMessage());
      refusal.initCause(exception);
      throw refusal;
    }
    return absolute;
  }

  /** Supplies the ordinary files of a recipe, synchronously, to its private directory. */
  @FunctionalInterface
  public interface DirectoryContents {
    /** Writes the tree's files before the directory is published. */
    void write(DirectoryWriter writer) throws IOException;
  }

  /** Writes one newly created file at a relative path, creating its parents if needed. */
  @FunctionalInterface
  public interface DirectoryWriter {
    /** Copies the supplied bytes while the caller owns the source stream. */
    void write(String relativePath, InputStream input) throws IOException;
  }

  /** Opens a provider directory without following a reparse point on any component. */
  public static SecretFolder openSecrets(Path root) throws IOException {
    return new SecretFolder(
        WindowsWorkbookPath.bind(root, root.resolve(".gridgrind-provider"), false));
  }

  /** Holds the exact provider directory until secret resolution is complete. */
  public static final class SecretFolder implements AutoCloseable {
    private final WindowsWorkbookPath binding;

    private SecretFolder(WindowsWorkbookPath binding) {
      this.binding = binding;
    }

    /** Opens the named ordinary provider file beneath the held directory. */
    public InputStream open(String name) throws IOException {
      return binding.openInput(name);
    }

    @Override
    public void close() throws IOException {
      binding.close();
    }
  }
}
