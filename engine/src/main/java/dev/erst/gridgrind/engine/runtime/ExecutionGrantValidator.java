package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.grant.RequestInputs;
import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.InspectionStep;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.plan.WorkbookStep;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestShape;
import dev.erst.gridgrind.core.source.SecretReference;
import java.io.IOException;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Objects;

/** Evaluates whether one resolved plan fits the authority supplied by its trusted host. */
final class ExecutionGrantValidator {
  private ExecutionGrantValidator() {}

  static List<ExecutionAuthorityDeniedException> violations(
      WorkbookPlan request, ExecutionGrant grant, RequestPathIdentity paths) throws IOException {
    Objects.requireNonNull(request, "request must not be null");
    Objects.requireNonNull(grant, "grant must not be null");
    Objects.requireNonNull(paths, "paths must not be null");
    List<ExecutionAuthorityDeniedException> violations = new ArrayList<>();
    requireSourceAuthority(request, grant, paths, violations);
    requireFormulaEnvironmentAuthority(request, grant, paths, violations);
    requireOperationAuthority(request, grant, violations);
    requirePublicationAuthority(request, grant, paths, violations);
    requireSecretAuthority(request, grant, violations);
    return List.copyOf(violations);
  }

  private static void requireSecretAuthority(
      WorkbookPlan request,
      ExecutionGrant grant,
      List<ExecutionAuthorityDeniedException> violations) {
    for (SecretReference reference : requestedSecretReferences(request)) {
      if (!grant.allowedSecretReferences().contains(reference)) {
        violations.add(
            new ExecutionAuthorityDeniedException(
                "host grant does not permit secret reference " + reference.id()));
      }
    }
  }

  private static List<SecretReference> requestedSecretReferences(WorkbookPlan request) {
    var references = new LinkedHashSet<SecretReference>();
    RequestInputs.forEach(
        request,
        input -> {
          if (input instanceof RequestInputs.Secret secret) references.add(secret.reference());
        });
    return List.copyOf(references);
  }

  private static void requireSourceAuthority(
      WorkbookPlan request,
      ExecutionGrant grant,
      RequestPathIdentity paths,
      List<ExecutionAuthorityDeniedException> violations)
      throws IOException {
    if (request.source() instanceof WorkbookPlan.WorkbookSource.ExistingFile existingFile) {
      requireReadableFile(
          grant, paths, paths.resolve(existingFile.path()), "source workbook", violations);
    }
  }

  private static void requireFormulaEnvironmentAuthority(
      WorkbookPlan request,
      ExecutionGrant grant,
      RequestPathIdentity paths,
      List<ExecutionAuthorityDeniedException> violations)
      throws IOException {
    for (var externalWorkbook : request.formulaEnvironment().externalWorkbooks()) {
      requireReadableFile(
          grant,
          paths,
          paths.resolve(externalWorkbook.path()),
          "formula external workbook",
          violations);
    }
  }

  private static void requireReadableFile(
      ExecutionGrant grant,
      RequestPathIdentity paths,
      Path path,
      String resourceKind,
      List<ExecutionAuthorityDeniedException> violations) {
    boolean allowed =
        grant.readableResources().stream()
            .filter(ExecutionGrant.ReadAuthority.File.class::isInstance)
            .map(ExecutionGrant.ReadAuthority.File.class::cast)
            .anyMatch(resource -> paths.matchesGrant(resource.path(), path));
    if (!allowed) {
      violations.add(
          new ExecutionAuthorityDeniedException(
              "host grant does not permit reading "
                  + resourceKind
                  + ": request path "
                  + path
                  + "; grant paths "
                  + GrantPathDescriptions.readable(grant)));
    }
  }

  private static void requireOperationAuthority(
      WorkbookPlan request,
      ExecutionGrant grant,
      List<ExecutionAuthorityDeniedException> violations) {
    var shape = ExecutionRequestPaths.requestShape(request);
    var steps = request.steps();
    for (int index = 0; index < steps.size(); index++) {
      requireStepAuthority(steps.get(index), index, shape, grant, violations);
    }
  }

  private static void requireStepAuthority(
      WorkbookStep step,
      int index,
      RequestShape shape,
      ExecutionGrant grant,
      List<ExecutionAuthorityDeniedException> violations) {
    String operationId = operationId(step);
    if (grant.operationIds().contains(operationId)) return;
    var context =
        new ProblemContext.ValidateStep(
            shape, ExecutionStepContextFactory.referenceFor(index, step), step.target());
    violations.add(
        new ExecutionAuthorityDeniedException(
            "host grant does not permit operation " + operationId, context));
  }

  private static String operationId(WorkbookStep step) {
    return switch (step) {
      case MutationStep mutation -> mutation.action().actionType();
      case AssertionStep assertion -> assertion.assertion().assertionType();
      case InspectionStep inspection -> inspection.query().queryType();
    };
  }

  private static void requirePublicationAuthority(
      WorkbookPlan request,
      ExecutionGrant grant,
      RequestPathIdentity paths,
      List<ExecutionAuthorityDeniedException> violations)
      throws IOException {
    switch (request.persistence()) {
      case WorkbookPlan.WorkbookPersistence.None _ -> {}
      case WorkbookPlan.WorkbookPersistence.SaveAs saveAs -> {
        Path requestedPath = paths.resolve(saveAs.path());
        if (!(grant.publicationAuthority()
                instanceof ExecutionGrant.PublicationAuthority.SaveAs allowed)
            || !paths.matchesGrant(allowed.path(), requestedPath)
            || allowed.ifExists() != saveAs.ifExists()
            || (saveAs.ifExists() == WorkbookPlan.WorkbookPersistence.IfExists.REPLACE_EXISTING
                && allowed.expectedDestinationSha256().isEmpty())) {
          violations.add(
              new ExecutionAuthorityDeniedException(
                  "host grant must permit the SAVE_AS mode, path and any required destination SHA-256 for "
                      + requestedPath
                      + "; grant path "
                      + (grant.publicationAuthority()
                              instanceof ExecutionGrant.PublicationAuthority.SaveAs granted
                          ? granted.path()
                          : "(none)")));
        }
      }
      case WorkbookPlan.WorkbookPersistence.Overwrite _ -> {
        if (!(grant.publicationAuthority()
                instanceof ExecutionGrant.PublicationAuthority.OverwriteSource allowed)
            || allowed.expectedDestinationSha256().isEmpty()) {
          violations.add(
              new ExecutionAuthorityDeniedException(
                  "host grant must supply the expected destination SHA-256 to overwrite the source workbook"));
        }
      }
    }
  }
}
