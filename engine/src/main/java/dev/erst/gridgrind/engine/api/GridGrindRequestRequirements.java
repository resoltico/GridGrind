package dev.erst.gridgrind.engine.api;

import java.util.Objects;

/** Public request-shape queries needed by transport adapters before execution starts. */
public final class GridGrindRequestRequirements {
  private GridGrindRequestRequirements() {}

  /** Returns true when host acceptance operands require the bound standard-input payload. */
  public static boolean requiresStandardInput(dev.erst.gridgrind.core.grant.ExecutionGrant grant) {
    return dev.erst.gridgrind.engine.runtime.SourceBackedInputRequirements.requiresStandardInput(
        Objects.requireNonNull(grant).acceptancePolicy());
  }
}
