package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.core.problem.RequestIntake;
import java.nio.file.Path;
import java.util.List;
import java.util.Optional;

/** The primary response destination checked so far for this invocation. */
final class CliResponseDestination {
  private final Optional<Path> requestedPath;
  private Optional<Path> path;

  CliResponseDestination(CliInvocation invocation) {
    requestedPath = invocation.responsePath();
    path = invocation.earlyResponsePath();
  }

  Optional<Path> path() {
    return path;
  }

  void checkRequest(
      RequestIntake intake,
      Optional<Path> requestPath,
      Optional<Path> executionRoot,
      Optional<Path> secretsProvider) {
    var fragments = intake.boundFragments();
    if (fragments.source().isPresent()
        || fragments.persistence().isPresent()
        || (fragments.formulaEnvironment().isPresent()
            && intake.byteOffsetAt("formulaEnvironment").isPresent())
        || fragments.steps().orElse(List.of()).stream()
            .anyMatch(step -> step.value().isPresent())) {
      CliExecutionArgumentValidation.validatePlanPaths(
          requestedPath, requestPath, executionRoot, secretsProvider, fragments);
      path = requestedPath;
    }
  }
}
