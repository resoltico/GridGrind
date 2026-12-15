package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.nio.file.Files;
import java.nio.file.Path;
import java.util.concurrent.TimeUnit;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.condition.EnabledOnOs;
import org.junit.jupiter.api.condition.OS;
import org.junit.jupiter.api.io.TempDir;

/** Exercises destination lock contention and recovery after a holder is killed. */
@EnabledOnOs({OS.LINUX, OS.MAC})
class DestinationWriterLockTest {
  @TempDir Path root;

  @Test
  void concurrentHolderIsBusyAndNormalCloseRemovesTheLock() throws Exception {
    Path lockFile = root.resolve(".output.xlsx.gridgrind-lock");
    try (RequestPathBinding binding = RequestPathBinding.bindWriteTarget("output.xlsx", root)) {
      try (DestinationWriterLock ignored = DestinationWriterLock.acquire(binding)) {
        assertTrue(Files.exists(lockFile));
        assertThrows(
            DestinationWriterBusyException.class, () -> DestinationWriterLock.acquire(binding));
      }
    }
    assertFalse(Files.exists(lockFile));
  }

  @Test
  void otherProcessCannotAcquireAfterVerificationOrLocalContention() throws Exception {
    Path lockFile = root.resolve(".output.xlsx.gridgrind-lock");
    Path contenderSource = root.resolve("LockContender.java");
    Files.writeString(
        contenderSource,
        """
        import java.nio.file.*;
        import java.nio.channels.*;
        public class LockContender {
          public static void main(String[] args) throws Exception {
            try (FileChannel channel = FileChannel.open(Path.of(args[0]), StandardOpenOption.WRITE);
                FileLock lock = channel.tryLock()) {
              System.out.println(lock == null ? "BUSY" : "ACQUIRED");
            }
          }
        }
        """);
    try (RequestPathBinding binding = RequestPathBinding.bindWriteTarget("output.xlsx", root);
        DestinationWriterLock ignored = DestinationWriterLock.acquire(binding)) {
      assertThrows(
          DestinationWriterBusyException.class, () -> DestinationWriterLock.acquire(binding));
      Process contender =
          new ProcessBuilder(
                  Path.of(System.getProperty("java.home"), "bin", "java").toString(),
                  contenderSource.toString(),
                  lockFile.toString())
              .redirectErrorStream(true)
              .start();
      try (var output = contender.inputReader()) {
        assertTrue(contender.waitFor(15, TimeUnit.SECONDS));
        assertEquals("BUSY", output.readLine());
        assertEquals(0, contender.exitValue());
      } finally {
        contender.destroyForcibly();
      }
    }
    assertFalse(Files.exists(lockFile));
  }

  @Test
  @SuppressWarnings(
      "PMD.ControlFlowInTest") // A failed assertion must still kill the holder process.
  void killedHolderLeavesAFileThatTheNextWriterReclaims() throws Exception {
    Path lockFile = root.resolve(".output.xlsx.gridgrind-lock");
    Path holderSource = root.resolve("LockHolder.java");
    Files.writeString(
        holderSource,
        """
        import java.nio.file.*;
        import java.nio.channels.*;
        public class LockHolder {
          public static void main(String[] args) throws Exception {
            try (FileChannel channel = FileChannel.open(Path.of(args[0]),
                StandardOpenOption.CREATE_NEW, StandardOpenOption.READ, StandardOpenOption.WRITE);
                FileLock lock = channel.lock()) {
              System.out.println("READY");
              Thread.sleep(60000);
            }
          }
        }
        """);
    Process holder =
        new ProcessBuilder(
                Path.of(System.getProperty("java.home"), "bin", "java").toString(),
                holderSource.toString(),
                lockFile.toString())
            .redirectErrorStream(true)
            .start();
    try {
      try (var output = holder.inputReader()) {
        assertEquals("READY", output.readLine());
      }
    } finally {
      holder.destroyForcibly();
      assertTrue(holder.waitFor(10, TimeUnit.SECONDS));
    }
    assertTrue(Files.exists(lockFile));
    try (RequestPathBinding binding = RequestPathBinding.bindWriteTarget("output.xlsx", root);
        DestinationWriterLock ignored = DestinationWriterLock.acquire(binding)) {
      assertTrue(Files.exists(lockFile));
    }
    assertFalse(Files.exists(lockFile));
  }
}
