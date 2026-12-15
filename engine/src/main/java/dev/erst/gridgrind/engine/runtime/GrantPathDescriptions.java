package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.ExecutionGrant;

/** Bounded rendering of file grant spellings for an authority refusal. */
final class GrantPathDescriptions {
  private GrantPathDescriptions() {}

  static String readable(ExecutionGrant grant) {
    var paths =
        grant.readableResources().stream()
            .filter(ExecutionGrant.ReadAuthority.File.class::isInstance)
            .map(ExecutionGrant.ReadAuthority.File.class::cast)
            .map(file -> file.path().toString())
            .limit(3)
            .toList();
    return paths.isEmpty() ? "(none)" : paths.toString();
  }
}
