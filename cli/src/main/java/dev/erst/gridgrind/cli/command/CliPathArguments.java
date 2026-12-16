package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.core.vocabulary.WindowsDeviceNames;
import java.nio.file.Files;
import java.nio.file.InvalidPathException;
import java.nio.file.Path;
import java.util.Objects;
import java.util.Optional;

/** Validates path-typed CLI arguments. */
public final class CliPathArguments {
  private static final String STANDARD_INPUT_PATH = "-";

  private CliPathArguments() {}

  /** Tests the explicit standard-input sentinel without reading the stream. */
  public static boolean isStandardInputPath(Optional<Path> path) {
    Objects.requireNonNull(path, "path must not be null");
    return path.isPresent() && isStandardInputPath(path.orElseThrow());
  }

  /** Tests the explicit standard-input sentinel without reading the stream. */
  public static boolean isStandardInputPath(Path path) {
    Objects.requireNonNull(path, "path must not be null");
    return STANDARD_INPUT_PATH.equals(path.toString());
  }

  static int nextValueIndex(String[] args, int flagIndex, String flagName) {
    int valueIndex = flagIndex + 1;
    if (valueIndex >= args.length) {
      throw new CliArgumentsException(
          flagName, "Missing value for " + flagName, ArgumentFailure.MISSING_VALUE);
    }
    return valueIndex;
  }

  static String requireNonBlankValue(String flagName, String value, String description) {
    if (value.isBlank()) {
      throw new CliArgumentsException(
          flagName, description + " must not be blank", ArgumentFailure.MISSING_VALUE);
    }
    return value;
  }

  static Path requirePathValue(
      String flagName, String value, String description, boolean allowStandardInput) {
    Path path = parsePathValue(flagName, value, description, allowStandardInput);
    if ("--response".equals(flagName)) requireResponseParent(path);
    if ("--temp-root".equals(flagName) && !Files.isDirectory(path)) {
      throw new CliArgumentsException(
          flagName,
          "--temp-root must name an existing directory",
          ArgumentFailure.DIRECTORY_REQUIRED);
    }
    return path;
  }

  static Path parsePathValue(
      String flagName, String value, String description, boolean allowStandardInput) {
    String normalized = requireNonBlankValue(flagName, value, description);
    if (!allowStandardInput && STANDARD_INPUT_PATH.equals(normalized)) {
      throw new CliArgumentsException(
          flagName,
          flagName + " does not allow the standard-input path sentinel '-'",
          ArgumentFailure.PATH_REQUIRED);
    }
    return parsePath(flagName, normalized);
  }

  private static Path parsePath(String flagName, String value) {
    if (System.getProperty("os.name").startsWith("Windows") && windowsDeviceName(value)) {
      throw new CliArgumentsException(
          flagName, flagName + " must not name a Windows device", ArgumentFailure.RESERVED_DEVICE);
    }
    try {
      return Path.of(value);
    } catch (InvalidPathException invalid) {
      throw new CliArgumentsException(
          flagName, flagName + " must name a valid path", ArgumentFailure.INVALID_PATH, invalid);
    }
  }

  private static void requireResponseParent(Path path) {
    Path parent = path.toAbsolutePath().getParent();
    if (parent == null) {
      throw new CliArgumentsException(
          "--response", "--response must name a file", ArgumentFailure.RESPONSE_FILE_REQUIRED);
    }
    if (!Files.isDirectory(parent)) {
      throw new CliArgumentsException(
          "--response",
          "--response parent directory must exist",
          ArgumentFailure.MISSING_RESPONSE_DIRECTORY);
    }
  }

  private static boolean windowsDeviceName(String path) {
    String portable = path.replace('\\', '/');
    int end = portable.length();
    while (end > 0 && portable.charAt(end - 1) == '/') end--;
    int start = portable.lastIndexOf('/', end - 1) + 1;
    String leaf = portable.substring(start, end);
    if (start == 0) leaf = leaf.replaceFirst("^[A-Za-z]:", "");
    return WindowsDeviceNames.isReserved(leaf);
  }
}
