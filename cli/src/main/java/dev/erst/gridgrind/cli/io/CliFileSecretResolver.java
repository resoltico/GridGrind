package dev.erst.gridgrind.cli.io;

import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.engine.api.GridGrindSecretResolver;
import dev.erst.gridgrind.engine.runtime.WindowsCliFiles;
import java.io.IOException;
import java.io.InputStream;
import java.nio.ByteBuffer;
import java.nio.channels.SeekableByteChannel;
import java.nio.charset.CharacterCodingException;
import java.nio.charset.CodingErrorAction;
import java.nio.charset.StandardCharsets;
import java.nio.file.DirectoryStream;
import java.nio.file.Files;
import java.nio.file.LinkOption;
import java.nio.file.OpenOption;
import java.nio.file.Path;
import java.nio.file.SecureDirectoryStream;
import java.nio.file.attribute.BasicFileAttributeView;
import java.nio.file.attribute.BasicFileAttributes;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;

/** Resolves one approved secret file through a no-follow directory capability. */
final class CliFileSecretResolver implements GridGrindSecretResolver, AutoCloseable {
  private static final int MAX_SECRET_BYTES = 65_536;
  private final Optional<SecureDirectoryStream<Path>> directory;
  private final Optional<WindowsCliFiles.SecretFolder> windowsDirectory;

  static CliFileSecretResolver open(Path root) throws IOException {
    Path normalizedRoot =
        Objects.requireNonNull(root, "root must not be null").toAbsolutePath().normalize();
    if (WindowsCliFiles.applies(normalizedRoot)) {
      return new CliFileSecretResolver(WindowsCliFiles.openSecrets(normalizedRoot));
    }
    if (Files.isSymbolicLink(normalizedRoot)) {
      throw new IOException("secret-provider root must not be a symbolic link");
    }
    return new CliFileSecretResolver(normalizedRoot);
  }

  private CliFileSecretResolver(Path normalizedRoot) throws IOException {
    this(openProviderDirectory(normalizedRoot));
  }

  private CliFileSecretResolver(WindowsCliFiles.SecretFolder directory) {
    this.directory = Optional.empty();
    this.windowsDirectory = Optional.of(directory);
  }

  private static DirectoryStream<Path> openProviderDirectory(Path normalizedRoot)
      throws IOException {
    Path root = Objects.requireNonNull(normalizedRoot, "normalizedRoot must not be null");
    return root.getFileSystem().provider().newDirectoryStream(root, entry -> true);
  }

  /**
   * Owns one already-open provider descriptor and rejects any filesystem without no-follow access.
   */
  CliFileSecretResolver(DirectoryStream<Path> directory) throws IOException {
    this.directory =
        Optional.of(
            requireSecureDirectory(
                Objects.requireNonNull(directory, "directory must not be null")));
    this.windowsDirectory = Optional.empty();
  }

  private static SecureDirectoryStream<Path> requireSecureDirectory(DirectoryStream<Path> candidate)
      throws IOException {
    if (!(candidate instanceof SecureDirectoryStream<Path> secureDirectory)) {
      candidate.close();
      throw new IOException(
          "secret-provider filesystem does not support no-follow directory access");
    }
    return secureDirectory;
  }

  @Override
  public char[] resolve(SecretReference reference) {
    Path leaf = leafName(reference);
    try {
      if (windowsDirectory.isPresent()) {
        return decode(readWindowsLeaf(windowsDirectory.orElseThrow(), leaf.toString()));
      }
      verifyRegularFile(leaf);
      return decode(readProviderLeaf(leaf));
    } catch (IOException exception) {
      throw new CliSecretReadException(reference.id(), exception);
    }
  }

  static Path leafName(SecretReference reference) {
    return Path.of(Objects.requireNonNull(reference, "reference must not be null").id());
  }

  private static ByteBuffer readWindowsLeaf(WindowsCliFiles.SecretFolder provider, String name)
      throws IOException {
    try (InputStream input = provider.open(name)) {
      byte[] bytes = input.readNBytes(MAX_SECRET_BYTES + 1);
      if (bytes.length > MAX_SECRET_BYTES) {
        throw new IllegalArgumentException("secret provider file exceeds 65536 bytes");
      }
      return ByteBuffer.wrap(bytes);
    }
  }

  private void verifyRegularFile(Path leaf) throws IOException {
    BasicFileAttributes attributes =
        directory
            .orElseThrow()
            .getFileAttributeView(leaf, BasicFileAttributeView.class, LinkOption.NOFOLLOW_LINKS)
            .readAttributes();
    if (!attributes.isRegularFile()) {
      throw new IOException("secret reference does not name a regular provider file");
    }
  }

  private ByteBuffer readProviderLeaf(Path leaf) throws IOException {
    try (SeekableByteChannel channel =
        directory
            .orElseThrow()
            .newByteChannel(
                leaf,
                Set.<OpenOption>of(
                    java.nio.file.StandardOpenOption.READ, LinkOption.NOFOLLOW_LINKS))) {
      if (channel.size() > MAX_SECRET_BYTES) {
        throw new IllegalArgumentException("secret provider file exceeds 65536 bytes");
      }
      ByteBuffer bytes = ByteBuffer.allocate(MAX_SECRET_BYTES + 1);
      while (channel.read(bytes) >= 0) {
        if (bytes.position() > MAX_SECRET_BYTES) {
          throw new IllegalArgumentException("secret provider file exceeds 65536 bytes");
        }
      }
      bytes.flip();
      return bytes;
    }
  }

  private static char[] decode(ByteBuffer bytes) {
    try {
      return StandardCharsets.UTF_8
          .newDecoder()
          .onMalformedInput(CodingErrorAction.REPORT)
          .onUnmappableCharacter(CodingErrorAction.REPORT)
          .decode(bytes)
          .toString()
          .toCharArray();
    } catch (CharacterCodingException exception) {
      throw new IllegalArgumentException("secret provider file is not valid UTF-8", exception);
    }
  }

  @Override
  public void close() throws IOException {
    if (windowsDirectory.isPresent()) {
      windowsDirectory.orElseThrow().close();
    } else {
      directory.orElseThrow().close();
    }
  }
}
