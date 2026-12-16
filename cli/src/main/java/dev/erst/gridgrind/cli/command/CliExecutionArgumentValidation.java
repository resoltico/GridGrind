package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.cli.io.CliExecutionBindingsFactory;
import dev.erst.gridgrind.cli.render.PathGuidance;
import dev.erst.gridgrind.core.grant.RequestInputs;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.RequestBoundFragments;
import java.nio.file.InvalidPathException;
import java.nio.file.Path;
import java.util.Objects;
import java.util.Optional;

/** Cross-flag validation for execution-style CLI invocations. */
final class CliExecutionArgumentValidation {
  private CliExecutionArgumentValidation() {}

  static void validateRequestRoot(Optional<Path> requestPath, Optional<Path> executionRootPath) {
    Objects.requireNonNull(requestPath, "requestPath must not be null");
    Objects.requireNonNull(executionRootPath, "executionRootPath must not be null");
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

  static void requireDistinctResponse(Optional<Path> response, Optional<Path> path, String role) {
    if (response.isPresent()
        && path.isPresent()
        && response
            .orElseThrow()
            .toAbsolutePath()
            .normalize()
            .equals(path.orElseThrow().toAbsolutePath().normalize())) {
      throw new CliArgumentsException(
          "--response",
          role + " and --response must not point to the same path",
          ArgumentFailure.RESPONSE_COLLISION);
    }
  }

  static void validatePlanPaths(
      Optional<Path> response,
      Optional<Path> requestPath,
      Optional<Path> executionRoot,
      Optional<Path> secretsProvider,
      RequestBoundFragments fragments) {
    if (response.isEmpty()) return;
    Path root = CliExecutionBindingsFactory.executionWorkingDirectory(requestPath, executionRoot);
    RequestInputs.forEach(
        fragments,
        input -> {
          switch (input) {
            case RequestInputs.File file ->
                requireDistinctResponse(
                    response, requestOwnedPath(root, file.path()), file.field());
            case RequestInputs.Secret secret ->
                requireDistinctResponse(
                    response,
                    secretsProvider.map(provider ->
                        CliExecutionBindingsFactory.secretFilePath(provider, secret.reference())),
                    "A referenced secret-provider file");
            case RequestInputs.StandardInput _ -> {}
          }
        });
    if (fragments.persistence().orElse(null)
        instanceof WorkbookPlan.WorkbookPersistence.SaveAs target) {
      requireDistinctResponse(response, requestOwnedPath(root, target.path()), "persistence.path");
    }
  }

  private static Optional<Path> requestOwnedPath(Path root, String authoredPath) {
    try {
      return Optional.of(root.resolve(authoredPath));
    } catch (InvalidPathException ignored) {
      // The workbook path validator reports syntax and authority failures.
      return Optional.empty();
    }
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
