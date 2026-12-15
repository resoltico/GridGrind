package dev.erst.gridgrind.core.grant;

import dev.erst.gridgrind.core.catalog.GridGrindProtocolContractSupport;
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
    if (request.source() instanceof WorkbookPlan.WorkbookSource.ExistingFile source) {
      collector.readablePath(source.path(), "source.path");
    }
    List<FormulaExternalWorkbookSpec> externals = request.formulaEnvironment().externalWorkbooks();
    for (int index = 0; index < externals.size(); index++) {
      collector.readablePath(
          externals.get(index).path(), "formulaEnvironment.externalWorkbooks[" + index + "].path");
    }
    Set<String> operations = new LinkedHashSet<>();
    for (var step : request.steps()) {
      switch (step) {
        case MutationStep mutation -> operations.add(mutation.action().actionType());
        case AssertionStep assertion -> operations.add(assertion.assertion().assertionType());
        case InspectionStep inspection -> operations.add(inspection.query().queryType());
      }
    }
    collector.visit(request, "");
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
    private final Set<String> paths = new LinkedHashSet<>();
    private final @Nullable Consumer<DeclaredPath> visitPath;
    private final Set<SecretReference> secrets = new LinkedHashSet<>();
    private final Set<Object> visited =
        Collections.newSetFromMap(new IdentityHashMap<Object, Boolean>());
    private boolean readsStandardInput;

    private Collector(@Nullable Consumer<DeclaredPath> visitPath) {
      this.visitPath = visitPath;
    }

    private void readablePath(String path, String field) {
      if (paths.add(path) && visitPath != null) {
        visitPath.accept(new DeclaredPath(path, field));
      }
    }

    private void visit(Object value, String field) {
      if (value == null
          || value instanceof String
          || value instanceof Number
          || value instanceof Boolean
          || value instanceof Enum<?>
          || !visited.add(value)) return;
      switch (value) {
        case BinarySourceSpec.File file -> readablePath(file.path(), member(field, "path"));
        case TextSourceSpec.Utf8File file -> readablePath(file.path(), member(field, "path"));
        case BinarySourceSpec.Stdin _, TextSourceSpec.Stdin _ -> readsStandardInput = true;
        case SecretReference secret -> secrets.add(secret);
        case Optional<?> optional -> optional.ifPresent(candidate -> visit(candidate, field));
        case Iterable<?> values -> visitIterable(values, field);
        default -> visitRecord(value, field);
      }
    }

    private void visitIterable(Iterable<?> values, String field) {
      int index = 0;
      for (Object value : values) {
        visit(value, visitPath == null ? "" : field + "[" + index + "]");
        index++;
      }
    }

    private void visitRecord(Object value, String field) {
      Class<?> type = value.getClass();
      if (!type.isRecord() || !type.getPackageName().startsWith("dev.erst.gridgrind.core.")) {
        return;
      }
      for (var component : type.getRecordComponents()) {
        try {
          String location =
              visitPath == null
                  ? ""
                  : member(field, GridGrindProtocolContractSupport.wireFieldName(component));
          visit(component.getAccessor().invoke(value), location);
        } catch (IllegalAccessException | InvocationTargetException failure) {
          throw new IllegalStateException("Cannot inspect request authority requirements", failure);
        }
      }
    }

    private static String member(String container, String name) {
      return container.isEmpty() ? name : container + "." + name;
    }
  }
}
