package dev.erst.gridgrind.core.grant;

import dev.erst.gridgrind.core.model.formula.FormulaExternalWorkbookSpec;
import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.InspectionStep;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.source.BinarySourceSpec;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.source.TextSourceSpec;
import java.lang.reflect.InvocationTargetException;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Collections;
import java.util.IdentityHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;
import java.util.function.Function;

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
    Objects.requireNonNull(request, "request must not be null");
    Set<String> paths = new LinkedHashSet<>();
    if (request.source() instanceof WorkbookPlan.WorkbookSource.ExistingFile source) {
      paths.add(source.path());
    }
    for (FormulaExternalWorkbookSpec external : request.formulaEnvironment().externalWorkbooks()) {
      paths.add(external.path());
    }
    Set<String> operations = new LinkedHashSet<>();
    for (var step : request.steps()) {
      switch (step) {
        case MutationStep mutation -> operations.add(mutation.action().actionType());
        case AssertionStep assertion -> operations.add(assertion.assertion().assertionType());
        case InspectionStep inspection -> operations.add(inspection.query().queryType());
      }
    }
    Collector collector = new Collector(paths);
    collector.visit(request);
    return new GrantRequirements(
        List.copyOf(paths),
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
              new ExecutionGrant.PublicationAuthority.OverwriteSource();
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

  /** Walks typed request values to find nested file, standard-input and secret references. */
  private static final class Collector {
    private final Set<String> paths;
    private final Set<SecretReference> secrets = new LinkedHashSet<>();
    private final Set<Object> visited =
        Collections.newSetFromMap(new IdentityHashMap<Object, Boolean>());
    private boolean readsStandardInput;

    private Collector(Set<String> paths) {
      this.paths = paths;
    }

    private void visit(Object value) {
      if (value == null
          || value instanceof String
          || value instanceof Number
          || value instanceof Boolean
          || value instanceof Enum<?>
          || !visited.add(value)) return;
      switch (value) {
        case BinarySourceSpec.File file -> paths.add(file.path());
        case TextSourceSpec.Utf8File file -> paths.add(file.path());
        case BinarySourceSpec.Stdin _, TextSourceSpec.Stdin _ -> readsStandardInput = true;
        case SecretReference secret -> secrets.add(secret);
        case Optional<?> optional -> optional.ifPresent(this::visit);
        case Iterable<?> values -> values.forEach(this::visit);
        default -> visitRecord(value);
      }
    }

    private void visitRecord(Object value) {
      Class<?> type = value.getClass();
      if (!type.isRecord() || !type.getPackageName().startsWith("dev.erst.gridgrind.core.")) {
        return;
      }
      for (var component : type.getRecordComponents()) {
        try {
          visit(component.getAccessor().invoke(value));
        } catch (IllegalAccessException | InvocationTargetException failure) {
          throw new IllegalStateException("Cannot inspect request authority requirements", failure);
        }
      }
    }
  }
}
