package dev.erst.gridgrind.core.grant;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.formula.FormulaEnvironmentSpec;
import dev.erst.gridgrind.core.model.formula.FormulaExternalWorkbookSpec;
import dev.erst.gridgrind.core.model.formula.FormulaMissingWorkbookPolicy;
import dev.erst.gridgrind.core.model.security.OoxmlOpenSecuritySpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceEncryptionSpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceSecuritySpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceSignatureSpec;
import dev.erst.gridgrind.core.model.security.OoxmlSignatureSpec;
import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.CellSelector;
import dev.erst.gridgrind.core.plan.ExecutionPolicySpec;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.source.TextSourceSpec;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.nio.file.Path;
import java.util.List;
import java.util.Optional;
import org.junit.jupiter.api.Test;

/** Checks that grant drafts reflect every typed request authority surface. */
class GrantRequirementsTest {
  @Test
  void derivesTheSigningFileAndSecretFromOnePlan() {
    var secret = new SecretReference("keystore-key");
    var plan =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.SaveAs(
                "signed.xlsx",
                WorkbookPlan.WorkbookPersistence.IfExists.REPLACE_EXISTING,
                new OoxmlPersistenceSecuritySpec(
                    new OoxmlPersistenceEncryptionSpec.None(),
                    new OoxmlPersistenceSignatureSpec.Sign(
                        OoxmlSignatureSpec.sameKeyPassword(
                            "signer.p12",
                            secret,
                            Optional.empty(),
                            dev.erst.gridgrind.core.vocabulary.ExcelOoxmlSignatureDigestAlgorithm
                                .SHA256,
                            Optional.empty())))),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());
    var paths = new java.util.ArrayList<GrantRequirements.DeclaredPath>();
    var needs = GrantRequirements.forRequest(plan, paths::add);
    assertEquals(List.of("signer.p12"), needs.readablePaths());
    assertEquals(List.of(secret), needs.secretReferences());
    assertEquals(
        List.of(
            new GrantRequirements.DeclaredPath(
                "signer.p12", "persistence.security.signature.signature.pkcs12Path"),
            new GrantRequirements.DeclaredPath("signed.xlsx", "persistence.path")),
        paths);
  }

  @Test
  void derivesPathsOperationsSecretsAndPublicationFromOnePlan() {
    var secret = new SecretReference("open-password");
    var request =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.ExistingFile(
                "input.xlsx", new OoxmlOpenSecuritySpec(Optional.of(secret))),
            new WorkbookPlan.WorkbookPersistence.SaveAs(
                "output.xlsx", WorkbookPlan.WorkbookPersistence.IfExists.REPLACE_EXISTING),
            ExecutionPolicySpec.defaults(),
            new FormulaEnvironmentSpec(
                List.of(new FormulaExternalWorkbookSpec("Budget", "external.xlsx")),
                FormulaMissingWorkbookPolicy.ERROR,
                List.of()),
            List.of(
                new MutationStep(
                    new StepId("write-file"),
                    new CellSelector.ByAddress(new SheetName("Data"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(TextSourceSpec.utf8File("payload.txt")))),
                new MutationStep(
                    new StepId("write-stdin"),
                    new CellSelector.ByAddress(new SheetName("Data"), new CellAddress("A2")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(TextSourceSpec.standardInput())))));

    GrantRequirements requirements = GrantRequirements.forRequest(request);
    assertEquals(
        List.of("input.xlsx", "external.xlsx", "payload.txt"), requirements.readablePaths());
    assertTrue(requirements.readsStandardInput());
    assertEquals(List.of("SET_CELL"), requirements.operationIds());
    assertEquals(List.of(secret), requirements.secretReferences());

    Path root = Path.of("work").toAbsolutePath().normalize();
    ExecutionGrant grant = requirements.toGrant(root::resolve, 4096);
    assertEquals(4096, grant.maxInputSnapshotBytes());
    assertEquals(4, grant.readableResources().size());
    assertInstanceOf(ExecutionGrant.ReadAuthority.Stdin.class, grant.readableResources().getLast());
    assertEquals(
        root.resolve("output.xlsx"),
        assertInstanceOf(
                ExecutionGrant.PublicationAuthority.SaveAs.class, grant.publicationAuthority())
            .path());
  }
}
