package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import java.nio.file.Path;
import java.util.List;

/** Derives the host resources and publication authority required by one generated plan. */
final class ExecutionGrantPlanResources {
  private ExecutionGrantPlanResources() {}

  static List<Path> readableFiles(WorkbookPlan plan, Path workingDirectory) {
    java.util.stream.Stream<Path> source =
        switch (plan.source()) {
          case WorkbookPlan.WorkbookSource.New _ -> java.util.stream.Stream.empty();
          case WorkbookPlan.WorkbookSource.ExistingFile existingFile ->
              java.util.stream.Stream.of(resolve(existingFile.path(), workingDirectory));
        };
    java.util.stream.Stream<Path> externalWorkbooks =
        plan.formulaEnvironment().externalWorkbooks().stream()
            .map(workbook -> resolve(workbook.path(), workingDirectory));
    return java.util.stream.Stream.concat(source, externalWorkbooks).distinct().toList();
  }

  static ExecutionGrant.PublicationAuthority publicationAuthority(
      dev.erst.gridgrind.core.plan.WorkbookPlan plan, Path workingDirectory) {
    var persistence = plan.persistence();
    return switch (persistence) {
      case WorkbookPlan.WorkbookPersistence.None _ ->
          new ExecutionGrant.PublicationAuthority.None();
      case WorkbookPlan.WorkbookPersistence.SaveAs saveAs ->
          new ExecutionGrant.PublicationAuthority.SaveAs(
              resolve(saveAs.path(), workingDirectory),
              saveAs.ifExists(),
              saveAs.ifExists()
                      == dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookPersistence.IfExists
                          .REPLACE_EXISTING
                  ? expectedDigest(resolve(saveAs.path(), workingDirectory))
                  : java.util.Optional.empty());
      case WorkbookPlan.WorkbookPersistence.Overwrite _ ->
          new ExecutionGrant.PublicationAuthority.OverwriteSource(
              plan.source()
                      instanceof
                      dev.erst.gridgrind.core.plan.WorkbookPlan.WorkbookSource.ExistingFile source
                  ? expectedDigest(resolve(source.path(), workingDirectory))
                  : java.util.Optional.of("0".repeat(64)));
    };
  }

  static java.util.Optional<String> expectedDigest(Path file) {
    try {
      return java.util.Optional.of(RequestPathDigest.sha256(file));
    } catch (java.nio.file.NoSuchFileException absentFixture) {
      return java.util.Optional.of("0".repeat(64));
    } catch (java.io.IOException failure) {
      throw new java.io.UncheckedIOException(failure);
    }
  }

  private static Path resolve(String rawPath, Path workingDirectory) {
    Path candidate = Path.of(rawPath);
    return (candidate.isAbsolute() ? candidate : workingDirectory.resolve(candidate))
        .toAbsolutePath()
        .normalize();
  }
}
