package dev.erst.gridgrind.cli;

import static java.lang.foreign.ValueLayout.ADDRESS;
import static java.lang.foreign.ValueLayout.JAVA_INT;

import java.lang.foreign.Arena;
import java.lang.foreign.FunctionDescriptor;
import java.lang.foreign.Linker;
import java.lang.foreign.MemorySegment;
import java.lang.foreign.SymbolLookup;
import java.lang.invoke.MethodHandle;
import java.nio.charset.StandardCharsets;

/** Win64 calls that read the process command line and reproduce the launcher's narrowing. */
final class WindowsCommandLineCalls {
  private static final int UTF8_CODE_PAGE = 65001;
  private static final int GB18030_CODE_PAGE = 54936;
  private static final int DEFAULT_CHAR = 0x40;
  private static final int ERR_INVALID_CHARS = 0x80;
  private static final int COMPOSITE_CHECK = 0x200;
  private static final int NO_BEST_FIT_CHARS = 0x400;

  private static final Linker LINKER = Linker.nativeLinker();
  private static final SymbolLookup KERNEL =
      SymbolLookup.libraryLookup("kernel32.dll", Arena.global());
  private static final MethodHandle COMMAND_LINE =
      call("GetCommandLineW", FunctionDescriptor.of(ADDRESS));
  private static final MethodHandle ACTIVE_CODE_PAGE =
      call("GetACP", FunctionDescriptor.of(JAVA_INT));
  private static final MethodHandle WIDE_TO_MULTI =
      call(
          "WideCharToMultiByte",
          FunctionDescriptor.of(
              JAVA_INT, JAVA_INT, JAVA_INT, ADDRESS, JAVA_INT, ADDRESS, JAVA_INT, ADDRESS,
              ADDRESS));
  private static final MethodHandle MULTI_TO_WIDE =
      call(
          "MultiByteToWideChar",
          FunctionDescriptor.of(
              JAVA_INT, JAVA_INT, JAVA_INT, ADDRESS, JAVA_INT, ADDRESS, JAVA_INT));

  private WindowsCommandLineCalls() {}

  /** Recovers this process's arguments from its UTF-16 command line. */
  static WindowsCommandLine.Outcome recoverProcessArguments(String[] delivered) {
    try {
      int codePage = (int) ACTIVE_CODE_PAGE.invokeExact();
      return WindowsCommandLine.recover(
          delivered, commandLine(), value -> narrow(value, codePage), codePage);
    } catch (RuntimeException | Error failure) {
      throw failure;
    } catch (Throwable failure) {
      throw new IllegalStateException("Could not read the Windows command line", failure);
    }
  }

  private static String commandLine() throws Throwable {
    MemorySegment line = (MemorySegment) COMMAND_LINE.invokeExact();
    return line.reinterpret(Long.MAX_VALUE).getString(0, StandardCharsets.UTF_16LE);
  }

  /**
   * Converts {@code value} to {@code codePage} and back with the flags of the bundled launcher's
   * conversion, matching the native GridGrind launcher's check.
   */
  static String narrow(String value, int codePage) {
    if (value.isEmpty()) {
      return value;
    }
    try {
      return convert(value, codePage);
    } catch (RuntimeException | Error failure) {
      throw failure;
    } catch (Throwable failure) {
      throw new IllegalStateException("Could not convert an argument", failure);
    }
  }

  private static String convert(String value, int codePage) throws Throwable {
    int flags =
        codePage == UTF8_CODE_PAGE || codePage == GB18030_CODE_PAGE
            ? ERR_INVALID_CHARS
            : DEFAULT_CHAR | COMPOSITE_CHECK | NO_BEST_FIT_CHARS;
    try (Arena arena = Arena.ofConfined()) {
      MemorySegment wide = arena.allocateFrom(value, StandardCharsets.UTF_16LE);
      int units = value.length();
      int bytes =
          (int)
              WIDE_TO_MULTI.invokeExact(
                  codePage,
                  flags,
                  wide,
                  units,
                  MemorySegment.NULL,
                  0,
                  MemorySegment.NULL,
                  MemorySegment.NULL);
      if (bytes <= 0) {
        throw new IllegalStateException("WideCharToMultiByte could not size an argument");
      }
      MemorySegment narrowed = arena.allocate(bytes);
      int written =
          (int)
              WIDE_TO_MULTI.invokeExact(
                  codePage,
                  flags,
                  wide,
                  units,
                  narrowed,
                  bytes,
                  MemorySegment.NULL,
                  MemorySegment.NULL);
      if (written <= 0) {
        throw new IllegalStateException("WideCharToMultiByte could not convert an argument");
      }
      MemorySegment widened = arena.allocate(2L * written);
      int count = (int) MULTI_TO_WIDE.invokeExact(codePage, 0, narrowed, written, widened, written);
      if (count <= 0) {
        throw new IllegalStateException("MultiByteToWideChar could not convert an argument");
      }
      return new String(
          widened.asSlice(0, 2L * count).toArray(java.lang.foreign.ValueLayout.JAVA_BYTE),
          StandardCharsets.UTF_16LE);
    }
  }

  private static MethodHandle call(String name, FunctionDescriptor descriptor) {
    return LINKER.downcallHandle(KERNEL.findOrThrow(name), descriptor);
  }
}
