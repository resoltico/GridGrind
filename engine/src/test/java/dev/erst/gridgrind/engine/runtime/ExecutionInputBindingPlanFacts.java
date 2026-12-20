package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.InspectionStep;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookStep;
import java.nio.file.Path;

/** Derives operation and publication facts for explicit executor-test input bindings. */
final class ExecutionInputBindingPlanFacts {
  private ExecutionInputBindingPlanFacts() {}

  static String operationId(WorkbookStep step) {
    return switch (step) {
      case MutationStep mutation -> mutation.action().actionType();
      case AssertionStep assertion -> assertion.assertion().assertionType();
      case InspectionStep inspection -> inspection.query().queryType();
    };
  }

  static ExecutionGrant.PublicationAuthority publicationAuthority(
      dev.erst.gridgrind.core.plan.WorkbookPlan plan, Path workingDirectory) {
    var persistence = plan.persistence();
    return switch (persistence) {
      case dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookPersistence.None _ ->
          new ExecutionGrant.PublicationAuthority.None();
      case dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookPersistence.SaveAs saveAs ->
          new ExecutionGrant.PublicationAuthority.SaveAs(
              resolve(saveAs.path(), workingDirectory),
              saveAs.ifExists(),
              saveAs.ifExists()
                      == dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookPersistence.IfExists
                          .REPLACE_EXISTING
                  ? ExecutionGrantPlanResources.expectedDigest(
                      resolve(saveAs.path(), workingDirectory))
                  : java.util.Optional.empty());
      case dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookPersistence.Overwrite _ ->
          new ExecutionGrant.PublicationAuthority.OverwriteSource(
              plan.source()
                      instanceof
                      dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookSource.ExistingFile source
                  ? ExecutionGrantPlanResources.expectedDigest(
                      resolve(source.path(), workingDirectory))
                  : java.util.Optional.of("0".repeat(64)));
    };
  }

  private static Path resolve(String rawPath, Path workingDirectory) {
    Path candidate = Path.of(rawPath);
    return (candidate.isAbsolute() ? candidate : workingDirectory.resolve(candidate))
        .toAbsolutePath()
        .normalize();
  }
}
