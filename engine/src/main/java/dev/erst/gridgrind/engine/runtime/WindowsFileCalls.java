package dev.erst.gridgrind.engine.runtime;

import static java.lang.foreign.ValueLayout.ADDRESS;
import static java.lang.foreign.ValueLayout.JAVA_BYTE;
import static java.lang.foreign.ValueLayout.JAVA_INT;
import static java.lang.foreign.ValueLayout.JAVA_LONG;
import static java.lang.foreign.ValueLayout.JAVA_SHORT;

import dev.erst.gridgrind.core.vocabulary.PathAccessMessages;
import java.io.IOException;
import java.io.InputStream;
import java.lang.foreign.Arena;
import java.lang.foreign.FunctionDescriptor;
import java.lang.foreign.Linker;
import java.lang.foreign.MemorySegment;
import java.lang.foreign.SymbolLookup;
import java.lang.invoke.MethodHandle;
import java.nio.charset.StandardCharsets;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.NoSuchFileException;
import java.util.regex.Pattern;

/** Win64 calls used by the local NTFS workbook adapter. Handles never become Java path opens. */
final class WindowsFileCalls {
  static final int ATTRIBUTES = 0x80;
  static final int READ = 0x80000000;
  static final int WRITE = 0x40000000;
  static final int DELETE = 0x10000;
  static final int TRAVERSE = 0x20;
  static final int OPEN = 1;
  static final int CREATE = 2;
  static final int DIRECTORY = 1;
  static final int ORDINARY_FILE = 0x40;
  static final int SHARE_READ = 1;
  static final int SHARE_READ_WRITE = 3;
  private static final int SYNCHRONIZE = 0x100000;
  private static final int REPARSE = 0x400;
  private static final Pattern SHORT_NAME_SHAPE =
      Pattern.compile("[^.]{1,6}~[0-9]+(?:\\.[^.]{0,3})?");

  private static final Linker LINKER = Linker.nativeLinker();
  private static final SymbolLookup KERNEL =
      SymbolLookup.libraryLookup("kernel32.dll", Arena.global());
  private static final SymbolLookup NT = SymbolLookup.libraryLookup("ntdll.dll", Arena.global());
  private static final MethodHandle CREATE_FILE =
      call(
          KERNEL,
          "CreateFileW",
          FunctionDescriptor.of(
              ADDRESS, ADDRESS, JAVA_INT, JAVA_INT, ADDRESS, JAVA_INT, JAVA_INT, ADDRESS));
  private static final MethodHandle CREATE_RELATIVE =
      call(
          NT,
          "NtCreateFile",
          FunctionDescriptor.of(
              JAVA_INT, ADDRESS, JAVA_INT, ADDRESS, ADDRESS, ADDRESS, JAVA_INT, JAVA_INT, JAVA_INT,
              JAVA_INT, ADDRESS, JAVA_INT));
  private static final MethodHandle SET_FILE =
      call(
          NT,
          "NtSetInformationFile",
          FunctionDescriptor.of(JAVA_INT, ADDRESS, ADDRESS, ADDRESS, JAVA_INT, JAVA_INT));
  private static final MethodHandle CLOSE =
      call(KERNEL, "CloseHandle", FunctionDescriptor.of(JAVA_INT, ADDRESS));
  private static final MethodHandle INFO =
      call(KERNEL, "GetFileInformationByHandle", FunctionDescriptor.of(JAVA_INT, ADDRESS, ADDRESS));
  private static final MethodHandle INFO_EX =
      call(
          KERNEL,
          "GetFileInformationByHandleEx",
          FunctionDescriptor.of(JAVA_INT, ADDRESS, JAVA_INT, ADDRESS, JAVA_INT));
  private static final MethodHandle VOLUME =
      call(
          KERNEL,
          "GetVolumeInformationByHandleW",
          FunctionDescriptor.of(
              JAVA_INT, ADDRESS, ADDRESS, JAVA_INT, ADDRESS, ADDRESS, ADDRESS, ADDRESS, JAVA_INT));
  private static final MethodHandle DRIVE =
      call(KERNEL, "GetDriveTypeW", FunctionDescriptor.of(JAVA_INT, ADDRESS));
  private static final MethodHandle NAME =
      call(
          KERNEL,
          "GetFinalPathNameByHandleW",
          FunctionDescriptor.of(JAVA_INT, ADDRESS, ADDRESS, JAVA_INT, JAVA_INT));
  private static final MethodHandle READ_FILE = ioCall("ReadFile");
  private static final MethodHandle WRITE_FILE = ioCall("WriteFile");
  private static final MethodHandle FLUSH =
      call(KERNEL, "FlushFileBuffers", FunctionDescriptor.of(JAVA_INT, ADDRESS));
  private static final MethodHandle SEEK =
      call(
          KERNEL,
          "SetFilePointerEx",
          FunctionDescriptor.of(JAVA_INT, ADDRESS, JAVA_LONG, ADDRESS, JAVA_INT));

  private WindowsFileCalls() {}

  @SuppressWarnings("PMD.ExceptionAsFlowControl") // A refused opened handle must be closed.
  static Handle drive(String root) throws IOException {
    try (Arena arena = Arena.ofConfined()) {
      MemorySegment name = wide(arena, root);
      if (number(DRIVE, name) != 3) {
        throw new UnsafePathAccessException("workbook paths require a local fixed NTFS drive");
      }
      MemorySegment value =
          (MemorySegment)
              invoke(
                  CREATE_FILE,
                  name,
                  ATTRIBUTES | TRAVERSE,
                  SHARE_READ_WRITE,
                  MemorySegment.NULL,
                  3,
                  0x02200000,
                  MemorySegment.NULL);
      if (value.address() == -1L || value.address() == 0) {
        throw new UnsafePathAccessException("cannot open the Windows execution drive");
      }
      Handle handle = new Handle(value);
      try {
        MemorySegment filesystem = arena.allocate(64, 2);
        require(
            number(
                VOLUME,
                value,
                MemorySegment.NULL,
                0,
                MemorySegment.NULL,
                MemorySegment.NULL,
                MemorySegment.NULL,
                filesystem,
                32),
            "read filesystem type");
        if (!"NTFS".equals(wideResult(filesystem, 32))) {
          throw new UnsafePathAccessException("workbook paths require local NTFS");
        }
        handle.directory();
        return handle;
      } catch (IOException | RuntimeException failure) {
        closeAfterFailure(handle, failure);
        throw failure;
      }
    }
  }

  static Handle open(Handle parent, String name, int access, int share, int disposition, int kind)
      throws IOException {
    if (disposition == CREATE) {
      requireCreatableName(name);
    }
    return open(parent, name, access, share, disposition, kind, 0);
  }

  static void requireCreatableName(String name) throws UnsafePathAccessException {
    if (SHORT_NAME_SHAPE.matcher(name).matches()) {
      throw new UnsafePathAccessException(PathAccessMessages.windowsShortName(name));
    }
  }

  static Handle openLock(Handle parent, String name) throws IOException {
    return open(parent, name, DELETE | READ | WRITE, 0, CREATE, ORDINARY_FILE, 0x1000);
  }

  @SuppressWarnings("PMD.ExceptionAsFlowControl") // A refused opened handle must be closed.
  private static Handle open(
      Handle parent, String name, int access, int share, int disposition, int kind, int options)
      throws IOException {
    try (Arena arena = Arena.ofConfined()) {
      MemorySegment text = wide(arena, name);
      // UNICODE_STRING, OBJECT_ATTRIBUTES and IO_STATUS_BLOCK have the same layouts on Win64
      // x64/ARM64.
      MemorySegment unicode = arena.allocate(16, 8);
      unicode.set(JAVA_SHORT, 0, (short) (name.length() * 2));
      unicode.set(JAVA_SHORT, 2, (short) ((name.length() + 1) * 2));
      unicode.set(ADDRESS, 8, text);
      MemorySegment attributes = arena.allocate(48, 8);
      attributes.set(JAVA_INT, 0, 48);
      attributes.set(ADDRESS, 8, parent.value);
      attributes.set(ADDRESS, 16, unicode);
      attributes.set(JAVA_INT, 24, 0x40); // OBJ_CASE_INSENSITIVE. Stored spelling is checked below.
      MemorySegment output = arena.allocate(ADDRESS);
      int status =
          number(
              CREATE_RELATIVE,
              output,
              access | ATTRIBUTES | SYNCHRONIZE,
              attributes,
              arena.allocate(16, 8),
              MemorySegment.NULL,
              0x80,
              share,
              disposition,
              0x00200020 | kind | options,
              MemorySegment.NULL,
              0);
      if (options == 0x1000
          && (status == 0xc0000035 || status == 0xc0000043 || status == 0xc0000056)) {
        throw new DestinationWriterBusyException(name);
      }
      ntStatus(status, name);
      Handle handle = new Handle(output.get(ADDRESS, 0));
      try {
        handle.identity();
        String stored = handle.storedName();
        if (!name.equals(stored)) {
          throw new UnsafePathAccessException(
              name.equalsIgnoreCase(stored)
                  ? "Windows path spelling differs from the stored name: " + name
                  : PathAccessMessages.windowsShortName(name));
        }
        if (kind == DIRECTORY) {
          handle.directory();
        }
        return handle;
      } catch (IOException | RuntimeException failure) {
        closeAfterFailure(handle, failure);
        throw failure;
      }
    }
  }

  /** One owned native file or directory handle. */
  static final class Handle implements AutoCloseable {
    private final MemorySegment value;

    private Handle(MemorySegment value) {
      this.value = value;
    }

    RequestPathTopology.Identity identity() throws IOException {
      try (Arena arena = Arena.ofConfined()) {
        MemorySegment info = arena.allocate(52, 4);
        require(number(INFO, value, info), "inspect opened NTFS entry");
        int attributes = info.get(JAVA_INT, 0);
        if ((attributes & REPARSE) != 0) {
          throw new UnsafePathAccessException("reparse points are not accepted in workbook paths");
        }
        return new RequestPathTopology.Identity(
            new FileKey(info.get(JAVA_INT, 28), info.get(JAVA_INT, 44), info.get(JAVA_INT, 48)),
            (attributes & 0x10) != 0);
      }
    }

    private void directory() throws IOException {
      if (!identity().directory()) {
        throw new UnsafePathAccessException("workbook parent is not an ordinary directory");
      }
      try (Arena arena = Arena.ofConfined()) {
        MemorySegment flags = arena.allocate(JAVA_INT);
        require(number(INFO_EX, value, 23, flags, 4), "inspect NTFS case sensitivity");
        if (flags.get(JAVA_INT, 0) != 0) {
          throw new UnsafePathAccessException("case-sensitive NTFS directories are not supported");
        }
      }
    }

    private String storedName() throws IOException {
      try (Arena arena = Arena.ofConfined()) {
        int capacity = 32768;
        MemorySegment buffer = arena.allocate(2L * capacity, 2);
        int length = number(NAME, value, buffer, capacity, 0);
        if (length <= 0 || length >= capacity) {
          throw new UnsafePathAccessException("cannot establish the stored NTFS entry name");
        }
        String resolved = wideResult(buffer, length);
        return resolved.substring(resolved.lastIndexOf('\\') + 1);
      }
    }

    int read(MemorySegment buffer, int count) throws IOException {
      return transfer(READ_FILE, buffer, count, "read authorized workbook");
    }

    void write(MemorySegment buffer, int count) throws IOException {
      int written = 0;
      while (written < count) {
        int step =
            transfer(WRITE_FILE, buffer.asSlice(written), count - written, "write staged workbook");
        if (step <= 0) {
          throw new IOException("NTFS staged workbook write made no progress");
        }
        written += step;
      }
    }

    void writeFrom(InputStream input) throws IOException {
      try (Arena arena = Arena.ofConfined()) {
        byte[] bytes = new byte[64 * 1024];
        MemorySegment buffer = arena.allocate(bytes.length);
        int count = input.read(bytes);
        while (count >= 0) {
          MemorySegment.copy(MemorySegment.ofArray(bytes), 0, buffer, 0, count);
          write(buffer, count);
          count = input.read(bytes);
        }
        flush();
      }
    }

    private int transfer(MethodHandle method, MemorySegment buffer, int count, String operation)
        throws IOException {
      try (Arena arena = Arena.ofConfined()) {
        MemorySegment moved = arena.allocate(JAVA_INT);
        require(number(method, value, buffer, count, moved, MemorySegment.NULL), operation);
        return moved.get(JAVA_INT, 0);
      }
    }

    void flush() throws IOException {
      require(number(FLUSH, value), "flush staged workbook");
    }

    void rewind() throws IOException {
      require(number(SEEK, value, 0L, MemorySegment.NULL, 0), "rewind staged workbook");
    }

    void publish(Handle parent, String name, boolean replace) throws IOException {
      try (Arena arena = Arena.ofConfined()) {
        MemorySegment rename = arena.allocate(544, 8);
        rename.set(JAVA_BYTE, 0, replace ? (byte) 1 : (byte) 0);
        rename.set(ADDRESS, 8, parent.value);
        byte[] text = name.getBytes(StandardCharsets.UTF_16LE);
        rename.set(JAVA_INT, 16, text.length);
        MemorySegment.copy(MemorySegment.ofArray(text), 0, rename, 20, text.length);
        int status = number(SET_FILE, value, arena.allocate(16, 8), rename, 544, 10);
        if (WindowsPublicationStatuses.definiteRenameStatus(status)) {
          throw new DestinationPublicationRefusedException(
              "NTFS refused workbook publication (NTSTATUS 0x" + Integer.toHexString(status) + ")",
              status == 0xc0000035,
              new IOException("NTSTATUS 0x" + Integer.toHexString(status)));
        }
        ntStatus(status, name);
      }
    }

    void deleteOnClose() throws IOException {
      try (Arena arena = Arena.ofConfined()) {
        MemorySegment disposition = arena.allocate(JAVA_BYTE);
        disposition.set(JAVA_BYTE, 0, (byte) 1);
        ntStatus(
            number(SET_FILE, value, arena.allocate(16, 8), disposition, 1, 13), "staged workbook");
      }
    }

    @Override
    public void close() throws IOException {
      require(number(CLOSE, value), "close NTFS handle");
    }
  }

  private static MemorySegment wide(Arena arena, String name) {
    byte[] data = name.getBytes(StandardCharsets.UTF_16LE);
    MemorySegment result = arena.allocate(data.length + 2L, 2);
    MemorySegment.copy(MemorySegment.ofArray(data), 0, result, 0, data.length);
    return result;
  }

  private static String wideResult(MemorySegment source, int chars) {
    int length = 0;
    while (length < chars && source.get(JAVA_SHORT, 2L * length) != 0) {
      length++;
    }
    return new String(source.asSlice(0, 2L * length).toArray(JAVA_BYTE), StandardCharsets.UTF_16LE);
  }

  private static void ntStatus(int status, String name) throws IOException {
    switch (status) {
      case 0xc0000034, 0xc000003a -> throw new NoSuchFileException(name);
      case 0xc0000035 -> throw new FileAlreadyExistsException(name);
      default -> {
        if (status < 0) {
          throw new UnsafePathAccessException(
              "NTFS operation refused for "
                  + name
                  + " (NTSTATUS 0x"
                  + Integer.toHexString(status)
                  + ")");
        }
      }
    }
  }

  private static void require(int result, String operation) throws IOException {
    if (result == 0) {
      throw new IOException("Windows could not " + operation);
    }
  }

  private static void closeAfterFailure(Handle handle, Exception failure) {
    try {
      handle.close();
    } catch (IOException cleanup) {
      failure.addSuppressed(cleanup);
    }
  }

  private static MethodHandle ioCall(String name) {
    return call(
        KERNEL,
        name,
        FunctionDescriptor.of(JAVA_INT, ADDRESS, ADDRESS, JAVA_INT, ADDRESS, ADDRESS));
  }

  private static MethodHandle call(
      SymbolLookup library, String name, FunctionDescriptor descriptor) {
    return LINKER.downcallHandle(library.findOrThrow(name), descriptor);
  }

  private static int number(MethodHandle call, Object... args) throws IOException {
    return (Integer) invoke(call, args);
  }

  private static Object invoke(MethodHandle call, Object... args) throws IOException {
    try {
      return call.invokeWithArguments(args);
    } catch (RuntimeException | Error failure) {
      throw failure;
    } catch (Throwable failure) {
      throw new IOException("Windows native file call failed", failure);
    }
  }

  private record FileKey(int volume, int highIndex, int lowIndex) {}
}
