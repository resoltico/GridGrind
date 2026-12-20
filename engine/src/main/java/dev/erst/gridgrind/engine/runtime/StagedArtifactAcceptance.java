package dev.erst.gridgrind.engine.runtime;

import java.io.IOException;
import java.nio.file.Path;
import java.util.Objects;

/** Host-required checks applied only after the staged artifact has reopened successfully. */
@FunctionalInterface
interface StagedArtifactAcceptance {
  /** Verifies one decrypted, structurally reopened staged workbook before publication. */
  void verify(
      Path materializedStagedWorkbook,
      dev.erst.gridgrind.engine.backend.xssf.@org.jspecify.annotations.Nullable XssfWorkbook
          reopened)
      throws IOException, PreservationFailedException, AssertionFailedException;

  /** Returns the explicit no-additional-requirements policy for a workflow with no such grant. */
  static StagedArtifactAcceptance none() {
    return (materializedStagedWorkbook, reopened) ->
        Objects.requireNonNull(
            materializedStagedWorkbook, "materializedStagedWorkbook must not be null");
  }
}
