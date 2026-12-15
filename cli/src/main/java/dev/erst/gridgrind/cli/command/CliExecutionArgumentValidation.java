package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.cli.render.PathGuidance;
import java.nio.file.Path;
import java.util.Objects;
import java.util.Optional;

/** Cross-flag validation for execution-style CLI invocations. */
final class CliExecutionArgumentValidation {
  private CliExecutionArgumentValidation() {}

  static void validateTerminalArguments(
      Optional<Path> requestPath, Optional<Path> executionRootPath, Optional<Path> responsePath) {
    validateTerminalArguments(requestPath, executionRootPath, Optional.empty(), responsePath);
  }

  static void validateTerminalArguments(
      Optional<Path> requestPath,
      Optional<Path> executionRootPath,
      Optional<Path> grantPath,
      Optional<Path> responsePath) {
    Objects.requireNonNull(requestPath, "requestPath must not be null");
    Objects.requireNonNull(executionRootPath, "executionRootPath must not be null");
    Objects.requireNonNull(grantPath, "grantPath must not be null");
    Objects.requireNonNull(responsePath, "responsePath must not be null");
    if (requestAndResponseSharePath(requestPath, responsePath)) {
      throw new CliArgumentsException(
          "--response",
          "--request and --response must not point to the same path",
          ArgumentFailure.RESPONSE_COLLISION);
    }
    if (stdinRequestMissingExecutionRoot(requestPath, executionRootPath)) {
      throw new CliArgumentsException(
          "--execution-root",
          PathGuidance.stdinExecutionRootRequiredMessage(),
          ArgumentFailure.MISSING_STDIN_ROOT);
    }
    if (fileRequestConflictsWithExecutionRoot(requestPath, executionRootPath)) {
      throw new CliArgumentsException(
          "--execution-root",
          "--execution-root cannot be combined with --request because the request file directory already owns request-root resolution",
          ArgumentFailure.FILE_REQUEST_WITH_ROOT);
    }
  }

  private static boolean requestAndResponseSharePath(
      Optional<Path> requestPath, Optional<Path> responsePath) {
    if (requestPath.isEmpty() || responsePath.isEmpty()) {
      return false;
    }
    return requestPath
        .orElseThrow()
        .toAbsolutePath()
        .normalize()
        .equals(responsePath.orElseThrow().toAbsolutePath().normalize());
  }

  private static boolean stdinRequestMissingExecutionRoot(
      Optional<Path> requestPath, Optional<Path> executionRootPath) {
    return CliPathArguments.isStandardInputPath(requestPath) && executionRootPath.isEmpty();
  }

  private static boolean fileRequestConflictsWithExecutionRoot(
      Optional<Path> requestPath, Optional<Path> executionRootPath) {
    return requestPath.isPresent()
        && !CliPathArguments.isStandardInputPath(requestPath)
        && executionRootPath.isPresent();
  }
}
