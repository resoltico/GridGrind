package dev.erst.gridgrind.core.grant;

import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.InspectionStep;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.source.SecretReference;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Objects;
import java.util.Set;
import java.util.function.Consumer;
import java.util.function.Function;
import org.jspecify.annotations.Nullable;

/** Authority required by an admitted request, before the host chooses a snapshot byte budget. */
public record GrantRequirements(
    List<String> readablePaths,
    boolean readsStandardInput,
    List<String> operationIds,
    WorkbookPlan.WorkbookPersistence persistence,
    List<SecretReference> secretReferences) {
  public GrantRequirements {
    readablePaths = List.copyOf(readablePaths);
    operationIds = List.copyOf(operationIds);
    Objects.requireNonNull(persistence, "persistence must not be null");
    secretReferences = List.copyOf(secretReferences);
  }

  /** Derives required authority from the request's typed sources, operations and persistence. */
  public static GrantRequirements forRequest(WorkbookPlan request) {
    return collectRequirements(request, null);
  }

  /** Derives authority and supplies each distinct path's first authored field for host review. */
  public static GrantRequirements forRequest(
      WorkbookPlan request, Consumer<DeclaredPath> visitPath) {
    return collectRequirements(request, Objects.requireNonNull(visitPath));
  }

  /** The authored text and JSON field of a file path used in the required authority. */
  public record DeclaredPath(String path, String field) {}

  private static GrantRequirements collectRequirements(
      WorkbookPlan request, @Nullable Consumer<DeclaredPath> visitPath) {
    Objects.requireNonNull(request, "request must not be null");
    var collector = new Collector(visitPath);
    RequestInputs.forEach(request, collector::add);
    Set<String> operations = new LinkedHashSet<>();
    for (var step : request.steps()) {
      switch (step) {
        case MutationStep mutation -> operations.add(mutation.action().actionType());
        case AssertionStep assertion -> operations.add(assertion.assertion().assertionType());
        case InspectionStep inspection -> operations.add(inspection.query().queryType());
      }
    }
    if (visitPath != null
        && request.persistence() instanceof WorkbookPlan.WorkbookPersistence.SaveAs save
        && !collector.paths.contains(save.path())) {
      visitPath.accept(new DeclaredPath(save.path(), "persistence.path"));
    }
    return new GrantRequirements(
        List.copyOf(collector.paths),
        collector.readsStandardInput,
        List.copyOf(operations),
        request.persistence(),
        List.copyOf(collector.secrets));
  }

  /**
   * Resolves the declared paths and builds a reviewable host grant with an explicit byte budget.
   */
  public ExecutionGrant toGrant(Function<String, Path> resolvePath, long maxInputSnapshotBytes) {
    Objects.requireNonNull(resolvePath, "resolvePath must not be null");
    List<ExecutionGrant.ReadAuthority> resources = new ArrayList<>();
    for (String path : readablePaths) {
      resources.add(new ExecutionGrant.ReadAuthority.File(resolvePath.apply(path)));
    }
    if (readsStandardInput) resources.add(new ExecutionGrant.ReadAuthority.Stdin());
    ExecutionGrant.PublicationAuthority publication =
        switch (persistence) {
          case WorkbookPlan.WorkbookPersistence.None _ ->
              new ExecutionGrant.PublicationAuthority.None();
          case WorkbookPlan.WorkbookPersistence.Overwrite _ ->
              new ExecutionGrant.PublicationAuthority.OverwriteSource(java.util.Optional.empty());
          case WorkbookPlan.WorkbookPersistence.SaveAs save ->
              new ExecutionGrant.PublicationAuthority.SaveAs(
                  resolvePath.apply(save.path()), save.ifExists());
        };
    return new ExecutionGrant(
        maxInputSnapshotBytes,
        resources,
        operationIds,
        new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
        publication,
        secretReferences,
        AcceptancePolicy.minimum());
  }

  /** Folds declared inputs into the draft authority and its first authored path locations. */
  private static final class Collector {
    private final Set<String> paths = new LinkedHashSet<>();
    private final @Nullable Consumer<DeclaredPath> visitPath;
    private final Set<SecretReference> secrets = new LinkedHashSet<>();
    private boolean readsStandardInput;

    private Collector(@Nullable Consumer<DeclaredPath> visitPath) {
      this.visitPath = visitPath;
    }

    private void readablePath(String path, String field) {
      if (paths.add(path) && visitPath != null) {
        visitPath.accept(new DeclaredPath(path, field));
      }
    }

    private void add(RequestInputs.Input input) {
      switch (input) {
        case RequestInputs.File file -> readablePath(file.path(), file.field());
        case RequestInputs.StandardInput _ -> readsStandardInput = true;
        case RequestInputs.Secret secret -> secrets.add(secret.reference());
      }
    }
  }
}
