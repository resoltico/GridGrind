package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.InspectionStep;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.plan.WorkbookStep;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestShape;
import dev.erst.gridgrind.core.semantics.OperationEffectFootprint;
import dev.erst.gridgrind.core.semantics.OperationSemantics;
import dev.erst.gridgrind.core.semantics.WorkbookOperationContracts;
import dev.erst.gridgrind.core.source.SecretReference;
import java.io.IOException;
import java.nio.file.Path;
import java.util.ArrayList;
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
    List<SecretReference> references = new ArrayList<>();
    if (request.source() instanceof WorkbookPlan.WorkbookSource.ExistingFile existingFile) {
      existingFile
          .security()
          .flatMap(dev.erst.gridgrind.core.model.security.OoxmlOpenSecuritySpec::passwordRef)
          .ifPresent(references::add);
    }
    switch (request.persistence()) {
      case WorkbookPlan.WorkbookPersistence.None _ -> {}
      case WorkbookPlan.WorkbookPersistence.SaveAs saveAs ->
          addPersistenceSecrets(saveAs.security(), references);
      case WorkbookPlan.WorkbookPersistence.Overwrite overwrite ->
          addPersistenceSecrets(overwrite.security(), references);
    }
    for (WorkbookStep step : request.steps()) {
      if (step instanceof MutationStep mutation) {
        switch (mutation.action()) {
          case dev.erst.gridgrind.core.plan.WorkbookMutationAction.SetSheetProtection protection ->
              protection.passwordRef().ifPresent(references::add);
          case dev.erst.gridgrind.core.plan.WorkbookMutationAction.SetWorkbookProtection
                  protection -> {
            protection.protection().workbookPasswordRef().ifPresent(references::add);
            protection.protection().revisionsPasswordRef().ifPresent(references::add);
          }
          default -> {}
        }
      }
    }
    return references.stream().distinct().toList();
  }

  private static void addPersistenceSecrets(
      java.util.Optional<dev.erst.gridgrind.core.model.security.OoxmlPersistenceSecuritySpec>
          security,
      List<SecretReference> references) {
    security.ifPresent(value -> {
      switch (value.encryption()) {
        case dev.erst.gridgrind.core.model.security.OoxmlPersistenceEncryptionSpec.None _ -> {}
        case dev.erst.gridgrind.core.model.security.OoxmlPersistenceEncryptionSpec.PreserveSource
                _ -> {}
        case dev.erst.gridgrind.core.model.security.OoxmlPersistenceEncryptionSpec.Encrypt
                encrypt ->
            references.add(encrypt.encryption().passwordRef());
      }
      switch (value.signature()) {
        case dev.erst.gridgrind.core.model.security.OoxmlPersistenceSignatureSpec.None _ -> {}
        case dev.erst.gridgrind.core.model.security.OoxmlPersistenceSignatureSpec.Sign sign -> {
          references.add(sign.signature().keystorePasswordRef());
          sign.signature().keyPasswordRef().ifPresent(references::add);
        }
      }
    });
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
              "host grant does not permit reading " + resourceKind + ": " + path));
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
    OperationFact operation = operationFact(step);
    boolean operationAllowed = grant.operationIds().contains(operation.id());
    if (operationAllowed
        && !(grant.targetAuthority()
            instanceof ExecutionGrant.WorkbookTargetAuthority.SelectedSheets)) {
      return;
    }
    var context =
        new ProblemContext.ValidateStep(
            shape, ExecutionStepContextFactory.referenceFor(index, step), step.target());
    if (!operationAllowed) {
      violations.add(
          new ExecutionAuthorityDeniedException(
              "host grant does not permit operation " + operation.id(), context));
    }
    requireTargetAuthority(step, operation, grant, context, violations);
  }

  private static void requireTargetAuthority(
      WorkbookStep step,
      OperationFact operation,
      ExecutionGrant grant,
      ProblemContext.ValidateStep context,
      List<ExecutionAuthorityDeniedException> violations) {
    if (!(grant.targetAuthority()
        instanceof ExecutionGrant.WorkbookTargetAuthority.SelectedSheets selectedSheets)) {
      return;
    }
    if (operation.semantics().footprint() == OperationEffectFootprint.CONSERVATIVE_WORKBOOK_WIDE) {
      violations.add(
          new ExecutionAuthorityDeniedException(
              "host grant must provide workbook-wide authority for " + operation.id(), context));
      return;
    }
    var exactSheets = ExecutionTargetScope.exactSheetNames(step.target());
    if (exactSheets.isEmpty()) {
      violations.add(
          new ExecutionAuthorityDeniedException(
              "host grant requires an exactly resolved target footprint for " + operation.id(),
              context));
      return;
    }
    for (String sheetName : exactSheets.orElseThrow()) {
      if (!selectedSheets.sheetNames().contains(sheetName)) {
        violations.add(
            new ExecutionAuthorityDeniedException(
                "host grant does not permit target sheet " + sheetName + " for " + operation.id(),
                context));
      }
    }
  }

  private static OperationFact operationFact(WorkbookStep step) {
    return switch (step) {
      case MutationStep mutation ->
          new OperationFact(
              mutation.action().actionType(),
              WorkbookOperationContracts.semanticsFor(mutation.action()));
      case AssertionStep assertion ->
          new OperationFact(
              assertion.assertion().assertionType(),
              WorkbookOperationContracts.semanticsFor(assertion.assertion()));
      case InspectionStep inspection ->
          new OperationFact(
              inspection.query().queryType(),
              WorkbookOperationContracts.semanticsFor(inspection.query()));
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
            || allowed.ifExists() != saveAs.ifExists()) {
          violations.add(
              new ExecutionAuthorityDeniedException(
                  "host grant does not permit SAVE_AS publication to " + requestedPath));
        }
      }
      case WorkbookPlan.WorkbookPersistence.Overwrite _ -> {
        if (!(grant.publicationAuthority()
            instanceof ExecutionGrant.PublicationAuthority.OverwriteSource)) {
          violations.add(
              new ExecutionAuthorityDeniedException(
                  "host grant does not permit overwriting the source workbook"));
        }
      }
    }
  }

  private record OperationFact(String id, OperationSemantics semantics) {
    private OperationFact {
      Objects.requireNonNull(id, "id must not be null");
      Objects.requireNonNull(semantics, "semantics must not be null");
    }
  }
}
