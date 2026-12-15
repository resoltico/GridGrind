package dev.erst.gridgrind.cli.command;

import java.nio.file.Files;
import java.nio.file.InvalidPathException;
import java.nio.file.Path;
import java.util.Objects;
import java.util.Optional;

/** Path-typed CLI argument helpers shared by parsing and fallback reporting. */
public final class CliPathArguments {
  private static final String STANDARD_INPUT_PATH = "-";

  private CliPathArguments() {}

  static Optional<Path> responsePath(String[] args) {
    Objects.requireNonNull(args, "args must not be null");
    return authoredPath(args, "--response", false);
  }

  static Optional<Path> requestPath(String[] args) {
    Objects.requireNonNull(args, "args must not be null");
    return authoredPath(args, "--request", true);
  }

  /** Returns a safe response target hint without overwriting the request file. */
  public static Optional<Path> responsePathHint(String[] args) {
    Objects.requireNonNull(args, "args must not be null");
    if (args.length == 0
        || CommandName.forToken(args[0]).isEmpty()
        || ("recipe".equals(args[0]) && args.length > 1 && "materialize".equals(args[1]))) {
      return Optional.empty();
    }
    try {
      Optional<Path> responsePath = responsePath(args);
      Optional<Path> requestPath = requestPath(args);
      if (responsePath.isPresent()
          && requestPath.isPresent()
          && !isStandardInputPath(requestPath)
          && responsePath
              .orElseThrow()
              .toAbsolutePath()
              .normalize()
              .equals(requestPath.orElseThrow().toAbsolutePath().normalize())) {
        return Optional.empty();
      }
      return responsePath;
    } catch (IllegalArgumentException exception) {
      return Optional.empty();
    }
  }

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
    String normalized = requireNonBlankValue(flagName, value, description);
    if (!allowStandardInput && STANDARD_INPUT_PATH.equals(normalized)) {
      throw new CliArgumentsException(
          flagName,
          flagName + " does not allow the standard-input path sentinel '-'",
          ArgumentFailure.PATH_REQUIRED);
    }
    Path path = parsePath(flagName, normalized);
    if ("--response".equals(flagName)) requireResponseParent(path);
    if ("--temp-root".equals(flagName) && !Files.isDirectory(path)) {
      throw new CliArgumentsException(
          flagName,
          "--temp-root must name an existing directory",
          ArgumentFailure.DIRECTORY_REQUIRED);
    }
    return path;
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
    String name = leaf.split("[.:]", 2)[0].stripTrailing().toUpperCase(java.util.Locale.ROOT);
    return "CON".equals(name)
        || "PRN".equals(name)
        || "AUX".equals(name)
        || "NUL".equals(name)
        || "CONIN$".equals(name)
        || "CONOUT$".equals(name)
        || name.matches("COM[1-9¹²³]")
        || name.matches("LPT[1-9¹²³]");
  }

  private static Optional<Path> authoredPath(
      String[] args, String flagName, boolean allowStandardInput) {
    Optional<Path> value = Optional.empty();
    int index = 0;
    while (index < args.length) {
      if (!flagName.equals(args[index])) {
        index++;
        continue;
      }
      if (value.isPresent()) {
        throw new CliArgumentsException(
            flagName, "Duplicate argument: " + flagName, ArgumentFailure.DUPLICATE_OPTION);
      }
      int valueIndex = nextValueIndex(args, index, flagName);
      value =
          Optional.of(
              requirePathValue(
                  flagName, args[valueIndex], flagName.substring(2) + " path", allowStandardInput));
      index = valueIndex + 1;
    }
    return value;
  }
}
