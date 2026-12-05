package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Path;
import java.util.Objects;

/** Host-only NTFS capabilities shared by workbook execution and the command-line adapter. */
public final class WindowsCliFiles {
  private WindowsCliFiles() {}

  /** Reports whether the path needs the native NTFS host adapter. */
  public static boolean applies(Path path) {
    return WindowsWorkbookPath.applies(path);
  }

  /** Creates a fully written response without replacing any existing destination. */
  public static void publishResponse(Path target, InputStream payload) throws IOException {
    WindowsWorkbookPath.validateSpelling(target.toString());
    Path absolute = target.toAbsolutePath().normalize();
    Path drive = Objects.requireNonNull(absolute.getRoot());
    try (WindowsWorkbookPath binding = WindowsWorkbookPath.bind(drive, absolute, true);
        WindowsWorkbookPath.Stage staged = binding.stage(".gridgrind-response-", ".tmp")) {
      staged.writeFrom(payload);
      staged.commit(false);
    }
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
