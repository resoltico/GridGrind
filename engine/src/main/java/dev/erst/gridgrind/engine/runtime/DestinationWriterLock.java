package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;
import java.nio.ByteBuffer;
import java.nio.channels.FileChannel;
import java.nio.channels.FileLock;
import java.nio.channels.OverlappingFileLockException;
import java.nio.channels.SeekableByteChannel;
import java.nio.charset.StandardCharsets;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.LinkOption;
import java.nio.file.NoSuchFileException;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.util.Set;
import java.util.UUID;

/** Serializes POSIX writers while reclaiming a lock file left by a killed process. */
final class DestinationWriterLock implements AutoCloseable {
  private static final int MAX_RETRIES = 8;
  private final RequestPathBinding binding;
  private final Path name;
  private final FileChannel channel;
  private final FileLock lock;
  private final String token;

  private DestinationWriterLock(
      RequestPathBinding binding, Path name, FileChannel channel, FileLock lock, String token) {
    this.binding = binding;
    this.name = name;
    this.channel = channel;
    this.lock = lock;
    this.token = token;
  }

  static DestinationWriterLock acquire(RequestPathBinding binding) throws IOException {
    Path name = Path.of(DestinationWriterLockName.forLeaf(binding.outputLeafName().toString()));
    for (int attempt = 0; attempt < MAX_RETRIES; attempt++) {
      try {
        SeekableByteChannel opened =
            binding.openSiblingChannel(
                name,
                Set.of(
                    StandardOpenOption.CREATE_NEW,
                    StandardOpenOption.READ,
                    StandardOpenOption.WRITE,
                    LinkOption.NOFOLLOW_LINKS));
        return claim(binding, name, opened);
      } catch (FileAlreadyExistsException existing) {
        if (!reapStale(binding, name)) {
          throw new DestinationWriterBusyException(binding.resolvedPath().toString(), existing);
        }
      }
    }
    throw new DestinationWriterBusyException(binding.resolvedPath().toString());
  }

  @SuppressWarnings("PMD.ExceptionAsFlowControl") // A failed claim closes its opened channel.
  private static DestinationWriterLock claim(
      RequestPathBinding binding, Path name, SeekableByteChannel opened) throws IOException {
    if (!(opened instanceof FileChannel channel)) {
      opened.close();
      throw new IOException("filesystem does not provide a lockable file channel");
    }
    try {
      FileLock lock = channel.tryLock();
      if (lock == null) {
        throw new DestinationWriterBusyException(binding.resolvedPath().toString());
      }
      String token = UUID.randomUUID().toString();
      writeToken(channel, token);
      if (!token.equals(readCurrentToken(binding, name))) {
        lock.close();
        throw new DestinationWriterBusyException(binding.resolvedPath().toString());
      }
      return new DestinationWriterLock(binding, name, channel, lock, token);
    } catch (OverlappingFileLockException failure) {
      channel.close();
      throw new DestinationWriterBusyException(binding.resolvedPath().toString(), failure);
    } catch (IOException failure) {
      channel.close();
      throw failure;
    }
  }

  @SuppressWarnings("PMD.CloseResource") // The opened channel is closed by its FileChannel view.
  private static boolean reapStale(RequestPathBinding binding, Path name) throws IOException {
    SeekableByteChannel opened;
    try {
      opened =
          binding.openSiblingChannel(
              name,
              Set.of(StandardOpenOption.READ, StandardOpenOption.WRITE, LinkOption.NOFOLLOW_LINKS));
    } catch (NoSuchFileException gone) {
      return true;
    }
    if (!(opened instanceof FileChannel channel)) {
      opened.close();
      throw new IOException("filesystem does not provide a lockable file channel");
    }
    try (channel) {
      FileLock lock;
      try {
        lock = channel.tryLock();
      } catch (OverlappingFileLockException busy) {
        return false;
      }
      if (lock == null) {
        return false;
      }
      try (lock) {
        String oldToken = readToken(channel);
        if (oldToken.equals(readCurrentToken(binding, name))) {
          try {
            binding.deleteSibling(name);
          } catch (NoSuchFileException gone) {
            return true;
          }
        }
        return true;
      }
    }
  }

  private static void writeToken(FileChannel channel, String token) throws IOException {
    channel.truncate(0);
    channel.position(0);
    ByteBuffer bytes = StandardCharsets.US_ASCII.encode(token);
    while (bytes.hasRemaining()) {
      channel.write(bytes);
    }
  }

  private static String readCurrentToken(RequestPathBinding binding, Path name) throws IOException {
    try (SeekableByteChannel current = binding.openSiblingReadChannel(name)) {
      return readToken(current);
    } catch (NoSuchFileException gone) {
      return "";
    }
  }

  private static String readToken(SeekableByteChannel channel) throws IOException {
    channel.position(0);
    ByteBuffer bytes = ByteBuffer.allocate(64);
    channel.read(bytes);
    bytes.flip();
    return StandardCharsets.US_ASCII.decode(bytes).toString();
  }

  @Override
  public void close() throws IOException {
    try (channel;
        lock) {
      if (token.equals(readCurrentToken(binding, name))) {
        binding.deleteSibling(name);
      }
    }
  }
}
