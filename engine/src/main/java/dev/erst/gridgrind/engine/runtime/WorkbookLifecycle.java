package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.model.formula.FormulaEnvironmentSpec;
import dev.erst.gridgrind.core.model.formula.FormulaExternalWorkbookSpec;
import dev.erst.gridgrind.core.model.formula.ResolvedExternalWorkbook;
import dev.erst.gridgrind.core.model.formula.ResolvedFormulaEnvironment;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceEncryptionSpec;
import dev.erst.gridgrind.core.model.security.ResolvedOpenSecurity;
import dev.erst.gridgrind.core.model.security.ResolvedPersistenceEncryption;
import dev.erst.gridgrind.core.model.security.ResolvedPersistenceSecurity;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.result.WorkbookResultPersistence;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookArtifactIo;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookArtifactWriteDisposition;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookTempFileFactory;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbook;
import dev.erst.gridgrind.engine.backend.xssf.XssfWorkbooks;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** Workbook open, persist, and temp-file cleanup helpers for executor workflows. */
final class WorkbookLifecycle {
  private final TempFileFactory tempFileFactory;

  WorkbookLifecycle(TempFileFactory tempFileFactory) {
    this.tempFileFactory =
        Objects.requireNonNull(tempFileFactory, "tempFileFactory must not be null");
  }

  XssfWorkbook openWorkbook(
      WorkbookPlan.WorkbookSource source,
      @Nullable FormulaEnvironmentSpec formulaEnvironment,
      ExecutionInputBindings bindings)
      throws IOException {
    return switch (source) {
      case WorkbookPlan.WorkbookSource.New _ ->
          XssfWorkbooks.create(materializeFormulaEnvironment(formulaEnvironment, bindings));
      case WorkbookPlan.WorkbookSource.ExistingFile existingFile -> {
        Path sourcePath =
            ExecutionRequestPaths.normalizePath(existingFile.path(), bindings.workingDirectory());
        Path materializedSource = materializeSource(existingFile, bindings);
        try {
          yield dev.erst.gridgrind.engine.security.SecurityAdapter.openWorkbook(
              materializedSource,
              sourcePath,
              materializeFormulaEnvironment(formulaEnvironment, bindings),
              ExecutionRequestPaths.materializeOpenSecurity(
                  existingFile.security().orElse(null), bindings),
              tempFileFactory::createTempFile);
        } catch (dev.erst.gridgrind.engine.backend.xssf.WorkbookNotOpenableException exception) {
          throw new dev.erst.gridgrind.engine.backend.xssf.WorkbookNotOpenableException(
              sourcePath, exception);
        }
      }
    };
  }

  /** Materializes an authorized source while retaining its original identity in failures. */
  static Path materializeSource(
      WorkbookPlan.WorkbookSource.ExistingFile source, ExecutionInputBindings bindings)
      throws IOException {
    try {
      return bindings
          .requestPathAccess()
          .materializeRead(source.path(), "source", "gridgrind-source-workbook-", ".xlsx");
    } catch (java.nio.file.NoSuchFileException exception) {
      throw new dev.erst.gridgrind.engine.backend.xssf.WorkbookNotFoundException(
          ExecutionRequestPaths.normalizePath(source.path(), bindings.workingDirectory()),
          exception);
    }
  }

  WorkbookResultPersistence.PersistenceOutcome persistWorkbook(
      XssfWorkbook workbook,
      WorkbookPlan.WorkbookSource source,
      WorkbookPlan.WorkbookPersistence persistence,
      ExecutionInputBindings bindings,
      StagedArtifactAcceptance stagedArtifactAcceptance)
      throws IOException, AssertionFailedException {
    Objects.requireNonNull(workbook, "workbook must not be null");
    if (persistence instanceof WorkbookPlan.WorkbookPersistence.None) {
      return new WorkbookResultPersistence.PersistenceOutcome.NotSaved();
    }
    if (persistence instanceof WorkbookPlan.WorkbookPersistence.Overwrite
        && !(source instanceof WorkbookPlan.WorkbookSource.ExistingFile)) {
      throw new IllegalArgumentException("OVERWRITE persistence requires an EXISTING source");
    }
    Optional<String> workbookFilename =
        Optional.of(bindings.requestPathAccess().outputPath().getFileName().toString());
    workbook.finalizeAuthoredCharts(workbookFilename);
    java.util.List<XssfWorkbook.ReboundChart> rebound =
        source instanceof WorkbookPlan.WorkbookSource.ExistingFile existing
            ? workbook.rebindImportedChartNames(
                ExecutionRequestPaths.normalizePath(existing.path(), bindings.workingDirectory())
                    .getFileName()
                    .toString(),
                workbookFilename.orElseThrow())
            : java.util.List.of();
    StagedArtifactAcceptance stagedWithCharts =
        (path, reopened) -> {
          workbook.verifyAuthoredCharts(Objects.requireNonNull(reopened), workbookFilename);
          for (var chart : rebound) chart.verify(reopened);
          stagedArtifactAcceptance.verify(path, reopened);
        };
    return switch (persistence) {
      case WorkbookPlan.WorkbookPersistence.None _ ->
          throw new IllegalStateException("A saved workbook needs a persistence target.");
      case WorkbookPlan.WorkbookPersistence.SaveAs saveAs -> {
        WorkbookResultPersistence.PublicationOutcome.Published publication =
            persistToBoundOutput(
                createStagingTarget(),
                stagedPath ->
                    workbook
                        .persistence()
                        .save(
                            stagedPath,
                            WorkbookArtifactWriteDisposition.CREATE_NEW,
                            ExecutionRequestPaths.persistenceOptions(saveAs, bindings),
                            tempFileFactory::createTempFile),
                bindings,
                source,
                saveAs,
                ExecutionRequestPaths.writeDisposition(saveAs),
                stagedWithCharts);
        yield new WorkbookResultPersistence.PersistenceOutcome.SavedAs(saveAs.path(), publication);
      }
      case WorkbookPlan.WorkbookPersistence.Overwrite overwrite -> {
        var existingFile = (WorkbookPlan.WorkbookSource.ExistingFile) source;
        WorkbookResultPersistence.PublicationOutcome.Published publication =
            persistToBoundOutput(
                createStagingTarget(),
                stagedPath ->
                    workbook
                        .persistence()
                        .save(
                            stagedPath,
                            WorkbookArtifactWriteDisposition.CREATE_NEW,
                            ExecutionRequestPaths.persistenceOptions(overwrite, bindings),
                            tempFileFactory::createTempFile),
                bindings,
                source,
                overwrite,
                WorkbookArtifactWriteDisposition.REPLACE_EXISTING,
                stagedWithCharts);
        yield new WorkbookResultPersistence.PersistenceOutcome.Overwritten(
            existingFile.path(), publication);
      }
    };
  }

  WorkbookResultPersistence.PersistenceOutcome persistStreamingWorkbook(
      Path materializedPath,
      WorkbookPlan.WorkbookPersistence persistence,
      WorkbookPlan.WorkbookSource source,
      ExecutionInputBindings bindings,
      StagedArtifactAcceptance stagedArtifactAcceptance)
      throws IOException, AssertionFailedException {
    Objects.requireNonNull(materializedPath, "materializedPath must not be null");
    return switch (persistence) {
      case WorkbookPlan.WorkbookPersistence.None _ ->
          new WorkbookResultPersistence.PersistenceOutcome.NotSaved();
      case WorkbookPlan.WorkbookPersistence.SaveAs saveAs -> {
        WorkbookResultPersistence.PublicationOutcome.Published publication =
            persistToBoundOutput(
                createStagingTarget(),
                stagedPath ->
                    WorkbookArtifactIo.persistMaterializedWorkbook(
                        materializedPath,
                        stagedPath,
                        ExecutionRequestPaths.sourcePackageSecurity(source),
                        ExecutionRequestPaths.sourceEncryptionPassword(source, bindings),
                        WorkbookArtifactWriteDisposition.CREATE_NEW,
                        ExecutionRequestPaths.persistenceOptions(saveAs, bindings)),
                bindings,
                source,
                saveAs,
                ExecutionRequestPaths.writeDisposition(saveAs),
                stagedArtifactAcceptance);
        yield new WorkbookResultPersistence.PersistenceOutcome.SavedAs(saveAs.path(), publication);
      }
      case WorkbookPlan.WorkbookPersistence.Overwrite overwrite -> {
        if (!(source instanceof WorkbookPlan.WorkbookSource.ExistingFile existingFile)) {
          throw new IllegalArgumentException("OVERWRITE persistence requires an EXISTING source");
        }
        WorkbookResultPersistence.PublicationOutcome.Published publication =
            persistToBoundOutput(
                createStagingTarget(),
                stagedPath ->
                    WorkbookArtifactIo.persistMaterializedWorkbook(
                        materializedPath,
                        stagedPath,
                        ExecutionRequestPaths.sourcePackageSecurity(source),
                        ExecutionRequestPaths.sourceEncryptionPassword(source, bindings),
                        WorkbookArtifactWriteDisposition.CREATE_NEW,
                        ExecutionRequestPaths.persistenceOptions(overwrite, bindings)),
                bindings,
                source,
                overwrite,
                WorkbookArtifactWriteDisposition.REPLACE_EXISTING,
                stagedArtifactAcceptance);
        yield new WorkbookResultPersistence.PersistenceOutcome.Overwritten(
            existingFile.path(), publication);
      }
    };
  }

  private Path createStagingTarget() throws IOException {
    return WorkbookTempFileFactory.prepareCreateNewTarget(
        tempFileFactory.createTempFile("gridgrind-persistence-stage-", ".xlsx"));
  }

  WorkbookResultPersistence.PublicationOutcome.Published persistToBoundOutput(
      Path stagedPath,
      StagedWorkbookWriter writer,
      ExecutionInputBindings bindings,
      WorkbookPlan.WorkbookSource source,
      WorkbookPlan.WorkbookPersistence persistence,
      WorkbookArtifactWriteDisposition disposition,
      StagedArtifactAcceptance stagedArtifactAcceptance)
      throws IOException, AssertionFailedException {
    try {
      writer.write(stagedPath);
      verifyStagedArtifact(stagedPath, source, persistence, bindings, stagedArtifactAcceptance);
      return bindings
          .requestPathAccess()
          .publishOutput(
              stagedPath,
              disposition,
              new WorkbookResultPersistence.PublicationOutcome.StagedArtifactVerification());
    } finally {
      deleteIfExists(stagedPath);
    }
  }

  private void verifyStagedArtifact(
      Path stagedPath,
      WorkbookPlan.WorkbookSource source,
      WorkbookPlan.WorkbookPersistence persistence,
      ExecutionInputBindings bindings,
      StagedArtifactAcceptance stagedArtifactAcceptance)
      throws IOException, AssertionFailedException {
    ResolvedPersistenceSecurity persistenceOptions =
        ExecutionRequestPaths.persistenceOptions(persistence, bindings);
    try (WorkbookArtifactIo.MaterializedWorkbook materialized =
        WorkbookArtifactIo.materializeWorkbook(
            stagedPath,
            stagedArtifactOpenOptions(persistenceOptions, source, bindings),
            tempFileFactory::createTempFile)) {
      requireRegularFile(materialized.workbookPath());
      if (!bindings
          .executionStrategy()
          .map(
              dev.erst.gridgrind.core.result.WorkbookExecutionEvidence.ExecutionStrategy
                  ::fullWorkbookMaterializationRequired)
          .orElse(true)) {
        stagedArtifactAcceptance.verify(materialized.workbookPath(), null);
        bindings.publicationFacts().stagedVerified = true;
        return;
      }
      try (XssfWorkbook reopened =
          XssfWorkbooks.open(materialized.workbookPath(), tempFileFactory::createTempFile)) {
        reopened.sheets().sheetCount();
        reopened.requireCompleteArrays();
        bindings.publicationFacts().stagedVerified = true;
        Objects.requireNonNull(
                stagedArtifactAcceptance, "stagedArtifactAcceptance must not be null")
            .verify(materialized.workbookPath(), reopened);
      }
    }
  }

  /** Requires a materialized staged artifact to be a regular file before workbook reopening. */
  static void requireRegularFile(Path materializedWorkbook) throws IOException {
    if (!Files.isRegularFile(materializedWorkbook)) {
      throw new IOException("staged workbook materialization did not produce a regular file");
    }
  }

  /** Derives the only valid reopen options for an already serialized staged artifact. */
  static ResolvedOpenSecurity stagedArtifactOpenOptions(
      ResolvedPersistenceSecurity persistenceOptions,
      WorkbookPlan.WorkbookSource source,
      ExecutionInputBindings bindings) {
    return switch (persistenceOptions.encryption()) {
      case OoxmlPersistenceEncryptionSpec.None _ -> new ResolvedOpenSecurity.Unencrypted();
      case ResolvedPersistenceEncryption.Encrypt encrypt ->
          new ResolvedOpenSecurity.Encrypted(encrypt.options().password());
      case OoxmlPersistenceEncryptionSpec.PreserveSource _ ->
          new ResolvedOpenSecurity.Encrypted(
              ExecutionRequestPaths.sourceEncryptionPassword(source, bindings)
                  .orElseThrow(() ->
                      new IllegalStateException(
                          "preserved source encryption requires a verified source password")));
    };
  }

  /** Writes one complete workbook package to an executor-private staging path. */
  @FunctionalInterface
  interface StagedWorkbookWriter {
    /** Writes the staged workbook package. */
    void write(Path stagedPath) throws IOException;
  }

  static void deleteIfExists(@Nullable Path path) {
    deleteIfExists(path, Files::deleteIfExists);
  }

  static void deleteIfExists(@Nullable Path path, PathDeleteOperation deleteOperation) {
    if (path == null) {
      return;
    }
    try {
      deleteOperation.deleteIfExists(path);
    } catch (IOException ignored) {
      // Best-effort cleanup for internal temporary files only.
    }
  }

  static ResolvedFormulaEnvironment materializeFormulaEnvironment(
      @Nullable FormulaEnvironmentSpec input, ExecutionInputBindings bindings) throws IOException {
    if (input == null) {
      return ResolvedFormulaEnvironment.defaults();
    }
    return new ResolvedFormulaEnvironment(
        externalWorkbookBindings(input, bindings),
        input.missingWorkbookPolicy(),
        input.udfToolpacks());
  }

  private static List<ResolvedExternalWorkbook> externalWorkbookBindings(
      FormulaEnvironmentSpec input, ExecutionInputBindings bindings) throws IOException {
    List<ResolvedExternalWorkbook> bindingsByName = new ArrayList<>();
    for (FormulaExternalWorkbookSpec externalWorkbook : input.externalWorkbooks()) {
      bindingsByName.add(materializeExternalWorkbook(externalWorkbook, bindings));
    }
    return List.copyOf(bindingsByName);
  }

  private static ResolvedExternalWorkbook materializeExternalWorkbook(
      FormulaExternalWorkbookSpec input, ExecutionInputBindings bindings) throws IOException {
    return new ResolvedExternalWorkbook(
        input.workbookName(),
        bindings
            .requestPathAccess()
            .materializeRead(
                input.path(),
                "formulaEnvironment.externalWorkbooks",
                "gridgrind-formula-workbook-",
                ".xlsx"));
  }
}
