package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.grant.GrantRequirements;
import dev.erst.gridgrind.engine.runtime.RequestPathReview;
import java.nio.file.Files;
import java.nio.file.Path;

/** Supplies host path and size facts to the core grant requirements for a reviewable draft. */
final class CliGrantDrafts {
  private CliGrantDrafts() {}

  static ExecutionGrant derive(RequestPathReview review) {
    GrantRequirements requirements = review.requirements();
    long sourceBytes = 0;
    for (String declared : requirements.readablePaths()) {
      Path input = review.resolvedPath(declared);
      long size = observedSize(input);
      sourceBytes = sourceBytes > Long.MAX_VALUE - size ? Long.MAX_VALUE : sourceBytes + size;
    }
    long doubled = sourceBytes > Long.MAX_VALUE / 2 ? Long.MAX_VALUE : sourceBytes * 2;
    long budget = requirements.readablePaths().isEmpty() ? 0 : Math.max(doubled, 1L << 20);
    if (requirements.readsStandardInput()) budget = Math.max(budget, 16L << 20);
    return requirements.toGrant(review::resolvedPath, budget);
  }

  private static long observedSize(Path input) {
    try {
      return Files.isRegularFile(input) ? Files.size(input) : 0;
    } catch (java.io.IOException unavailable) {
      return 0;
    }
  }
}
