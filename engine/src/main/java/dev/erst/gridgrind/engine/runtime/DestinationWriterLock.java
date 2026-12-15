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
import java.util.HashSet;
import java.util.Optional;
import java.util.Set;
import java.util.UUID;
import java.util.concurrent.locks.ReentrantLock;

/** Serializes POSIX writers while reclaiming a lock file left by a killed process. */
final class DestinationWriterLock implements AutoCloseable {
  private static final int MAX_RETRIES = 8;
  // POSIX record locks can be released by closing another descriptor for the same inode.
  // Serialize local opens and closes, and check this set before opening an existing lock.
  private static final ReentrantLock LOCAL_COORDINATION = new ReentrantLock();
  private static final Set<RequestPathTopology.Identity> HELD = new HashSet<>();
  private final RequestPathBinding binding;
  private final Path name;
  private final RequestPathTopology.Identity identity;
  private final FileChannel channel;
  private final FileLock lock;
  private final SeekableByteChannel verification;

  private DestinationWriterLock(
      RequestPathBinding binding,
      Path name,
      RequestPathTopology.Identity identity,
      FileChannel channel,
      FileLock lock,
      SeekableByteChannel verification) {
    this.binding = binding;
    this.name = name;
    this.identity = identity;
    this.channel = channel;
    this.lock = lock;
    this.verification = verification;
  }

  static DestinationWriterLock acquire(RequestPathBinding binding) throws IOException {
    Path name = Path.of(DestinationWriterLockName.forLeaf(binding.outputLeafName().toString()));
    LOCAL_COORDINATION.lock();
    try {
      for (int attempt = 0; attempt < MAX_RETRIES; attempt++) {
        var acquired = tryAcquire(binding, name);
        if (acquired.isPresent()) {
          return acquired.orElseThrow();
        }
      }
    } finally {
      LOCAL_COORDINATION.unlock();
    }
    throw new DestinationWriterBusyException(binding.resolvedPath().toString());
  }

  private static Optional<DestinationWriterLock> tryAcquire(RequestPathBinding binding, Path name)
      throws IOException {
    SeekableByteChannel opened;
    try {
      opened =
          binding.openSiblingChannel(
              name,
              Set.of(
                  StandardOpenOption.CREATE_NEW,
                  StandardOpenOption.READ,
                  StandardOpenOption.WRITE,
                  LinkOption.NOFOLLOW_LINKS));
    } catch (FileAlreadyExistsException existing) {
      if (!reapStale(binding, name)) {
        throw new DestinationWriterBusyException(binding.resolvedPath().toString(), existing);
      }
      return Optional.empty();
    }
    return Optional.of(claim(binding, name, requireFileChannel(opened)));
  }

  @SuppressWarnings("PMD.ExceptionAsFlowControl") // A failed claim closes its opened descriptors.
  private static DestinationWriterLock claim(
      RequestPathBinding binding, Path name, FileChannel channel) throws IOException {
    try {
      FileLock lock = channel.tryLock();
      if (lock == null) {
        throw new DestinationWriterBusyException(binding.resolvedPath().toString());
      }
      String token = UUID.randomUUID().toString();
      ByteBuffer bytes = StandardCharsets.US_ASCII.encode(token);
      while (bytes.hasRemaining()) {
        channel.write(bytes);
      }
      var identity = binding.siblingIdentity(name);
      SeekableByteChannel verification = binding.openSiblingReadChannel(name);
      try {
        if (!token.equals(readToken(verification)) || !isNamed(binding, name, identity)) {
          throw new DestinationWriterBusyException(binding.resolvedPath().toString());
        }
        HELD.add(identity);
        return new DestinationWriterLock(binding, name, identity, channel, lock, verification);
      } catch (IOException | RuntimeException failure) {
        verification.close();
        throw failure;
      }
    } catch (OverlappingFileLockException failure) {
      channel.close();
      throw new DestinationWriterBusyException(binding.resolvedPath().toString(), failure);
    } catch (IOException | RuntimeException failure) {
      channel.close();
      throw failure;
    }
  }

  private static boolean reapStale(RequestPathBinding binding, Path name) throws IOException {
    try {
      var identity = binding.siblingIdentity(name);
      if (HELD.contains(identity)) {
        return false;
      }
      try (var channel =
              requireFileChannel(
                  binding.openSiblingChannel(
                      name,
                      Set.of(
                          StandardOpenOption.READ,
                          StandardOpenOption.WRITE,
                          LinkOption.NOFOLLOW_LINKS)));
          var lock = channel.tryLock()) {
        if (lock == null) {
          return false;
        }
        if (isNamed(binding, name, identity)) {
          binding.deleteSibling(name);
        }
        return true;
      }
    } catch (NoSuchFileException gone) {
      return true;
    } catch (OverlappingFileLockException busy) {
      return false;
    }
  }

  private static boolean isNamed(
      RequestPathBinding binding, Path name, RequestPathTopology.Identity identity)
      throws IOException {
    try {
      return identity.equals(binding.siblingIdentity(name));
    } catch (NoSuchFileException gone) {
      return false;
    }
  }

  private static FileChannel requireFileChannel(SeekableByteChannel opened) throws IOException {
    if (opened instanceof FileChannel channel) {
      return channel;
    }
    opened.close();
    throw new IOException("filesystem does not provide a lockable file channel");
  }

  private static String readToken(SeekableByteChannel channel) throws IOException {
    ByteBuffer bytes = ByteBuffer.allocate(64);
    channel.read(bytes);
    bytes.flip();
    return StandardCharsets.US_ASCII.decode(bytes).toString();
  }

  @Override
  public void close() throws IOException {
    LOCAL_COORDINATION.lock();
    try {
      if (!channel.isOpen()) {
        return;
      }
      try (channel;
          lock;
          verification) {
        if (isNamed(binding, name, identity)) {
          binding.deleteSibling(name);
        }
      } finally {
        HELD.remove(identity);
      }
    } finally {
      LOCAL_COORDINATION.unlock();
    }
  }
}
