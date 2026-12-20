package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.model.formula.FormulaEnvironmentSpec;
import dev.erst.gridgrind.core.model.security.OoxmlEncryptionSpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceEncryptionSpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceSecuritySpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceSignatureSpec;
import dev.erst.gridgrind.core.plan.ExecutionPolicySpec;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.vocabulary.ExcelOoxmlWriteCipher;
import dev.erst.gridgrind.core.vocabulary.ExcelOoxmlWriteHash;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.nio.file.Path;
import java.util.List;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Exercises trusted-host admission decisions before workbook or resource access begins. */
class ExecutionGrantValidatorTest {
  @TempDir Path root;

  @Test
  void readDenialNamesRequestedAndGrantedPaths() throws Exception {
    WorkbookPlan request =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.ExistingFile("input.xlsx"),
            new WorkbookPlan.WorkbookPersistence.None(),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());
    ExecutionGrant grant =
        new ExecutionGrant(
            1024,
            List.of(new ExecutionGrant.ReadAuthority.File(root.resolve("other.xlsx"))),
            List.of(),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.None(),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());
    String message =
        ExecutionGrantValidator.violations(request, grant, new RequestPathIdentity(root))
            .getFirst()
            .getMessage();
    assertTrue(message.contains(root.resolve("input.xlsx").toString()));
    assertTrue(message.contains(root.resolve("other.xlsx").toString()));
  }

  @Test
  void acceptsAnExactlyAuthorizedSaveAsPlan() throws Exception {
    WorkbookPlan request = saveAsPlan();
    Path output = root.resolve("report.xlsx");
    ExecutionGrant grant =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of("ENSURE_SHEET"),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.SaveAs(
                output, WorkbookPlan.WorkbookPersistence.IfExists.REJECT),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());

    assertTrue(
        ExecutionGrantValidator.violations(request, grant, new RequestPathIdentity(root))
            .isEmpty());
  }

  @Test
  void rejectsAnOperationAbsentFromTheHostGrant() throws Exception {
    ExecutionGrant grant =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of(),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.SaveAs(
                root.resolve("report.xlsx"), WorkbookPlan.WorkbookPersistence.IfExists.REJECT),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());

    List<ExecutionAuthorityDeniedException> violations =
        ExecutionGrantValidator.violations(saveAsPlan(), grant, new RequestPathIdentity(root));

    assertEquals(1, violations.size());
    assertEquals(
        "host grant does not permit operation ENSURE_SHEET", violations.getFirst().getMessage());
  }

  @Test
  void rejectsMismatchedSaveAsAndOverwritePublicationAuthorities() throws Exception {
    ExecutionGrant noPublication =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of("ENSURE_SHEET"),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.None(),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());
    WorkbookPlan overwrite =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.ExistingFile("input.xlsx"),
            new WorkbookPlan.WorkbookPersistence.Overwrite(java.util.Optional.empty()),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());

    assertEquals(
        "host grant must permit the SAVE_AS mode, path and any required destination SHA-256 for "
            + root.resolve("report.xlsx")
            + "; grant path (none)",
        ExecutionGrantValidator.violations(
                saveAsPlan(), noPublication, new RequestPathIdentity(root))
            .getLast()
            .getMessage());
    assertEquals(
        "host grant must supply the expected destination SHA-256 to overwrite the source workbook",
        ExecutionGrantValidator.violations(overwrite, noPublication, new RequestPathIdentity(root))
            .getLast()
            .getMessage());
    ExecutionGrant wrongSaveAs =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of("ENSURE_SHEET"),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.SaveAs(
                root.resolve("different.xlsx"),
                WorkbookPlan.WorkbookPersistence.IfExists.REPLACE_EXISTING),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());
    assertEquals(
        "host grant must permit the SAVE_AS mode, path and any required destination SHA-256 for "
            + root.resolve("report.xlsx")
            + "; grant path "
            + root.resolve("different.xlsx"),
        ExecutionGrantValidator.violations(saveAsPlan(), wrongSaveAs, new RequestPathIdentity(root))
            .getLast()
            .getMessage());
    ExecutionGrant wrongCollisionPolicy =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of("ENSURE_SHEET"),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.SaveAs(
                root.resolve("report.xlsx"),
                WorkbookPlan.WorkbookPersistence.IfExists.REPLACE_EXISTING),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());
    assertEquals(
        "host grant must permit the SAVE_AS mode, path and any required destination SHA-256 for "
            + root.resolve("report.xlsx")
            + "; grant path "
            + root.resolve("report.xlsx"),
        ExecutionGrantValidator.violations(
                saveAsPlan(), wrongCollisionPolicy, new RequestPathIdentity(root))
            .getLast()
            .getMessage());
  }

  @Test
  void evaluatesEveryPersistenceEncryptionAlternativeForSecretAuthority() throws Exception {
    WorkbookPlan preservedSourceEncryption =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.SaveAs(
                "report.xlsx",
                WorkbookPlan.WorkbookPersistence.IfExists.REJECT,
                new OoxmlPersistenceSecuritySpec(
                    new OoxmlPersistenceEncryptionSpec.PreserveSource(),
                    new OoxmlPersistenceSignatureSpec.None())),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());
    ExecutionGrant noSecretGrant =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of(),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.SaveAs(
                root.resolve("report.xlsx"), WorkbookPlan.WorkbookPersistence.IfExists.REJECT),
            List.of(),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());

    assertTrue(
        ExecutionGrantValidator.violations(
                preservedSourceEncryption, noSecretGrant, new RequestPathIdentity(root))
            .isEmpty());
    WorkbookPlan plaintext =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.SaveAs(
                "report.xlsx",
                WorkbookPlan.WorkbookPersistence.IfExists.REJECT,
                OoxmlPersistenceSecuritySpec.none()),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());
    assertTrue(
        ExecutionGrantValidator.violations(plaintext, noSecretGrant, new RequestPathIdentity(root))
            .isEmpty());

    SecretReference encryptionPassword = new SecretReference("encryption-password");
    WorkbookPlan encrypted =
        WorkbookPlan.standard(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.SaveAs(
                "report.xlsx",
                WorkbookPlan.WorkbookPersistence.IfExists.REJECT,
                new OoxmlPersistenceSecuritySpec(
                    new OoxmlPersistenceEncryptionSpec.Encrypt(
                        new OoxmlEncryptionSpec(
                            encryptionPassword,
                            ExcelOoxmlWriteCipher.AES_256,
                            ExcelOoxmlWriteHash.SHA_512)),
                    new OoxmlPersistenceSignatureSpec.None())),
            ExecutionPolicySpec.defaults(),
            FormulaEnvironmentSpec.empty(),
            List.of());
    ExecutionGrant encryptedGrant =
        new ExecutionGrant(
            16L * 1024 * 1024,
            List.of(),
            List.of(),
            new ExecutionGrant.WorkbookTargetAuthority.WorkbookWide(),
            new ExecutionGrant.PublicationAuthority.SaveAs(
                root.resolve("report.xlsx"), WorkbookPlan.WorkbookPersistence.IfExists.REJECT),
            List.of(encryptionPassword),
            dev.erst.gridgrind.core.grant.AcceptancePolicy.minimum());

    assertTrue(
        ExecutionGrantValidator.violations(encrypted, encryptedGrant, new RequestPathIdentity(root))
            .isEmpty());
  }

  private WorkbookPlan saveAsPlan() {
    return WorkbookPlan.standard(
        new WorkbookPlan.WorkbookSource.New(),
        new WorkbookPlan.WorkbookPersistence.SaveAs(
            "report.xlsx", WorkbookPlan.WorkbookPersistence.IfExists.REJECT),
        ExecutionPolicySpec.defaults(),
        FormulaEnvironmentSpec.empty(),
        List.of(
            new MutationStep(
                new StepId("ensure-sheet"),
                new SheetSelector.ByName(new SheetName("Budget")),
                new WorkbookMutationAction.EnsureSheet())));
  }
}
