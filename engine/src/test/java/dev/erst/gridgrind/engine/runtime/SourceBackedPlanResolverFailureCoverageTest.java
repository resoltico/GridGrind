package dev.erst.gridgrind.engine.runtime;

import static dev.erst.gridgrind.engine.runtime.ExecutorTestPlanSupport.*;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;
import static org.junit.jupiter.api.Assumptions.assumeTrue;

import dev.erst.gridgrind.core.grant.RequestInputs;
import dev.erst.gridgrind.core.model.chart.ChartTitleSpec;
import dev.erst.gridgrind.core.model.drawing.CommentSpec;
import dev.erst.gridgrind.core.model.drawing.EmbeddedObjectSpec;
import dev.erst.gridgrind.core.model.drawing.PictureDataSpec;
import dev.erst.gridgrind.core.model.print.HeaderFooterTextSpec;
import dev.erst.gridgrind.core.model.style.RichTextRunSpec;
import dev.erst.gridgrind.core.model.validation.DataValidationErrorAlertSpec;
import dev.erst.gridgrind.core.model.validation.DataValidationPromptSpec;
import dev.erst.gridgrind.core.model.validation.DataValidationRuleSpec;
import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.plan.*;
import dev.erst.gridgrind.core.plan.AssertionStep;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.CellSelector;
import dev.erst.gridgrind.core.plan.DrawingMutationAction;
import dev.erst.gridgrind.core.plan.InspectionStep;
import dev.erst.gridgrind.core.plan.SheetSelector;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.source.BinarySourceSpec;
import dev.erst.gridgrind.core.source.TextSourceSpec;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import dev.erst.gridgrind.core.vocabulary.ExcelDataValidationErrorStyle;
import dev.erst.gridgrind.core.vocabulary.ExcelPictureFormat;
import dev.erst.gridgrind.core.vocabulary.SheetName;
import dev.erst.gridgrind.core.vocabulary.StepId;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.attribute.PosixFileAttributeView;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.List;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.condition.OS;
import org.junit.jupiter.api.function.Executable;
import org.junit.jupiter.api.io.TempDir;

/** Source-backed resolver failure and predicate coverage. */
class SourceBackedPlanResolverFailureCoverageTest extends SourceBackedPlanResolverTestSupport {
  @Test
  void resolveRejectsWhitespaceDirectoryInvalidPathsAndEmptyBinarySources(
      @TempDir Path workingDirectory) throws IOException {
    Files.writeString(workingDirectory.resolve("blank.txt"), "   ", StandardCharsets.UTF_8);
    Files.writeString(workingDirectory.resolve("empty.txt"), "", StandardCharsets.UTF_8);
    Path directory = Files.createDirectory(workingDirectory.resolve("dir"));

    WorkbookPlan blankCellTextPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(TextSourceSpec.utf8File("blank.txt"))))));
    assertEquals(
        "cell text must not be blank",
        assertThrows(
                IllegalArgumentException.class,
                () ->
                    SourceBackedPlanResolver.resolve(
                        blankCellTextPlan,
                        ExecutionInputBindingsFixtureSupport.bindings(
                            workingDirectory, blankCellTextPlan)))
            .getMessage());

    WorkbookPlan emptyRichTextRunPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.RichText(
                            List.of(
                                new RichTextRunSpec(
                                    TextSourceSpec.utf8File("empty.txt"),
                                    java.util.Optional.empty())))))));
    assertEquals(
        "rich-text run must not be empty",
        assertThrows(
                IllegalArgumentException.class,
                () ->
                    SourceBackedPlanResolver.resolve(
                        emptyRichTextRunPlan,
                        ExecutionInputBindingsFixtureSupport.bindings(
                            workingDirectory, emptyRichTextRunPlan)))
            .getMessage());

    WorkbookPlan directoryPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(
                            TextSourceSpec.utf8File(directory.getFileName().toString()))))));
    assertDirectoryInputRefused(() ->
        SourceBackedPlanResolver.resolve(
            directoryPlan,
            ExecutionInputBindingsFixtureSupport.bindings(workingDirectory, directoryPlan)));

    WorkbookPlan invalidPathPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(TextSourceSpec.utf8File("\0bad"))))));
    InputSourceReadException invalidPathFailure =
        assertThrows(
            InputSourceReadException.class,
            () ->
                SourceBackedPlanResolver.resolve(
                    invalidPathPlan,
                    ExecutionInputBindingsFixtureSupport.bindings(
                        workingDirectory, invalidPathPlan)));
    assertTrue(invalidPathFailure.getMessage().contains("Invalid cell text path"));

    WorkbookPlan missingBinaryPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget")),
                    new DrawingMutationAction.SetPicture(
                        picture(
                            "Logo",
                            new PictureDataSpec(
                                ExcelPictureFormat.PNG, BinarySourceSpec.file("missing.bin")),
                            twoCellAnchor(),
                            null)))));
    InputSourceNotFoundException missingBinaryFailure =
        assertThrows(
            InputSourceNotFoundException.class,
            () ->
                SourceBackedPlanResolver.resolve(
                    missingBinaryPlan,
                    ExecutionInputBindingsFixtureSupport.bindings(
                        workingDirectory, missingBinaryPlan)));
    assertEquals("picture payload", missingBinaryFailure.inputKind());

    WorkbookPlan emptyBinaryPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget")),
                    new DrawingMutationAction.SetEmbeddedObject(
                        new EmbeddedObjectSpec(
                            "Payload",
                            "Payload",
                            "payload.bin",
                            "open",
                            BinarySourceSpec.standardInput(),
                            inlinePictureData(),
                            twoCellAnchor())))));
    assertEquals(
        "embedded-object payload must not be empty",
        assertThrows(
                IllegalArgumentException.class,
                () ->
                    SourceBackedPlanResolver.resolve(
                        emptyBinaryPlan,
                        ExecutionInputBindingsFixtureSupport.bindings(
                            workingDirectory, new byte[0])))
            .getMessage());
  }

  private static void assertDirectoryInputRefused(Executable resolve) {
    if (OS.WINDOWS.isCurrentOs()) {
      var failure = assertThrows(UnsafePathAccessException.class, resolve);
      assertEquals("NTFS operation refused for dir (NTSTATUS 0xc00000ba)", failure.getMessage());
    } else {
      var failure = assertThrows(InputSourceReadException.class, resolve);
      assertTrue(failure.getMessage().contains("Failed to read cell text file"));
    }
  }

  @Test
  void resolveRejectsSymbolicLinksInTextAndBinarySources(@TempDir Path workingDirectory)
      throws IOException {
    assumeTrue(
        Files.getFileStore(workingDirectory)
            .supportsFileAttributeView(PosixFileAttributeView.class),
        "The self-referential symbolic-link fixtures require a POSIX filesystem.");
    Files.createSymbolicLink(workingDirectory.resolve("text-loop.txt"), Path.of("text-loop.txt"));
    Files.createSymbolicLink(
        workingDirectory.resolve("binary-loop.bin"), Path.of("binary-loop.bin"));

    WorkbookPlan textLoopPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(TextSourceSpec.utf8File("text-loop.txt"))))));
    UnsafePathAccessException textLoopFailure =
        assertThrows(
            UnsafePathAccessException.class,
            () ->
                SourceBackedPlanResolver.resolve(
                    textLoopPlan,
                    ExecutionInputBindingsFixtureSupport.bindings(workingDirectory, textLoopPlan)));
    assertTrue(textLoopFailure.getMessage().contains("symbolic links are not accepted"));

    WorkbookPlan binaryLoopPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new SheetSelector.ByName(new SheetName("Budget")),
                    new DrawingMutationAction.SetPicture(
                        picture(
                            "Logo",
                            new PictureDataSpec(
                                ExcelPictureFormat.PNG, BinarySourceSpec.file("binary-loop.bin")),
                            twoCellAnchor(),
                            null)))));
    UnsafePathAccessException binaryLoopFailure =
        assertThrows(
            UnsafePathAccessException.class,
            () ->
                SourceBackedPlanResolver.resolve(
                    binaryLoopPlan,
                    ExecutionInputBindingsFixtureSupport.bindings(
                        workingDirectory, binaryLoopPlan)));
    assertTrue(binaryLoopFailure.getMessage().contains("symbolic links are not accepted"));
  }

  @Test
  void helperPredicatesCoverRemainingSourceBackedBranches() throws IOException {
    assertFalse(
        RequestInputs.requiresStandardInput(
            new AssertionStep(
                new StepId("assert-owner"),
                new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                new CellAssertion.Value(
                    new dev.erst.gridgrind.core.model.value.CellValue.Text("Owner")))));
    assertFalse(
        RequestInputs.requiresStandardInput(
            new InspectionStep(
                new StepId("inspect-cells"),
                new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                new SheetIntrospectionQuery.GetCells())));

    assertFalse(RequestInputs.requiresStandardInput(new CellValueSpec.NumberValue(1.0d)));
    assertFalse(RequestInputs.requiresStandardInput(new CellValueSpec.BooleanValue(true)));
    assertFalse(
        RequestInputs.requiresStandardInput(new CellValueSpec.Date(LocalDate.of(2026, 4, 18))));
    assertFalse(
        RequestInputs.requiresStandardInput(
            new CellValueSpec.DateTime(LocalDateTime.of(2026, 4, 18, 12, 30))));
    assertFalse(
        RequestInputs.requiresStandardInput(
            new CellValueSpec.RawFormula(TextSourceSpec.inline("LAMBDA(x,x+1)(A1)"))));
    assertTrue(
        RequestInputs.requiresStandardInput(
            new CellValueSpec.RawFormula(TextSourceSpec.standardInput())));

    assertFalse(
        RequestInputs.requiresStandardInput(
            new CommentSpec(
                TextSourceSpec.inline("Ada"),
                "Ada",
                false,
                java.util.Optional.of(
                    List.of(
                        new RichTextRunSpec(
                            TextSourceSpec.inline("Ada"), java.util.Optional.empty()))),
                java.util.Optional.empty())));
    assertTrue(
        RequestInputs.requiresStandardInput(
            new CommentSpec(
                TextSourceSpec.inline("Ada"),
                "Ada",
                false,
                java.util.Optional.of(
                    List.of(
                        new RichTextRunSpec(
                            TextSourceSpec.standardInput(), java.util.Optional.empty()))),
                java.util.Optional.empty())));

    assertFalse(
        RequestInputs.requiresStandardInput(
            picture("Logo", inlinePictureData(), twoCellAnchor(), TextSourceSpec.inline("Logo"))));
    assertTrue(
        RequestInputs.requiresStandardInput(
            picture(
                "Logo",
                new PictureDataSpec(ExcelPictureFormat.PNG, BinarySourceSpec.standardInput()),
                twoCellAnchor(),
                null)));

    assertFalse(RequestInputs.requiresStandardInput(new ChartTitleSpec.None()));
    assertFalse(RequestInputs.requiresStandardInput(new ChartTitleSpec.Formula("Budget!$A$1")));
    assertFalse(
        RequestInputs.requiresStandardInput(
            new ChartTitleSpec.Text(TextSourceSpec.inline("Title"))));
    assertTrue(
        RequestInputs.requiresStandardInput(
            new ChartTitleSpec.Text(TextSourceSpec.standardInput())));

    assertFalse(
        RequestInputs.requiresStandardInput(
            simpleShape("Shape", twoCellAnchor(), "roundRect", TextSourceSpec.inline("Shape"))));
    assertFalse(
        RequestInputs.requiresStandardInput(
            simpleShape("Shape", twoCellAnchor(), "roundRect", null)));

    assertFalse(
        RequestInputs.requiresStandardInput(
            dataValidation(
                new DataValidationRuleSpec.ExplicitList(List.of("Open")),
                false,
                false,
                new DataValidationPromptSpec(
                    TextSourceSpec.inline("Prompt"), TextSourceSpec.inline("Body"), false),
                new DataValidationErrorAlertSpec(
                    ExcelDataValidationErrorStyle.STOP,
                    TextSourceSpec.inline("Alert"),
                    TextSourceSpec.inline("Body"),
                    false))));
    assertTrue(
        RequestInputs.requiresStandardInput(
            dataValidation(
                new DataValidationRuleSpec.ExplicitList(List.of("Open")),
                false,
                false,
                null,
                new DataValidationErrorAlertSpec(
                    ExcelDataValidationErrorStyle.STOP,
                    TextSourceSpec.standardInput(),
                    TextSourceSpec.inline("Body"),
                    false))));

    assertFalse(
        RequestInputs.requiresStandardInput(
            new DataValidationPromptSpec(
                TextSourceSpec.inline("Prompt"), TextSourceSpec.inline("Body"), false)));
    assertTrue(
        RequestInputs.requiresStandardInput(
            new DataValidationPromptSpec(
                TextSourceSpec.inline("Prompt"), TextSourceSpec.standardInput(), false)));

    assertFalse(
        RequestInputs.requiresStandardInput(
            new DataValidationErrorAlertSpec(
                ExcelDataValidationErrorStyle.STOP,
                TextSourceSpec.inline("Alert"),
                TextSourceSpec.inline("Body"),
                false)));
    assertTrue(
        RequestInputs.requiresStandardInput(
            new DataValidationErrorAlertSpec(
                ExcelDataValidationErrorStyle.STOP,
                TextSourceSpec.standardInput(),
                TextSourceSpec.inline("Body"),
                false)));

    assertFalse(
        RequestInputs.requiresStandardInput(
            printLayoutWithHeader(
                new HeaderFooterTextSpec(
                    TextSourceSpec.inline("left"),
                    TextSourceSpec.inline("center"),
                    TextSourceSpec.inline("right")))));
    assertTrue(
        RequestInputs.requiresStandardInput(
            printLayoutWithFooter(
                new HeaderFooterTextSpec(
                    TextSourceSpec.standardInput(),
                    TextSourceSpec.inline(""),
                    TextSourceSpec.inline("")))));

    assertFalse(
        RequestInputs.requiresStandardInput(
            new HeaderFooterTextSpec(
                TextSourceSpec.inline("left"),
                TextSourceSpec.inline("center"),
                TextSourceSpec.inline("right"))));
    assertTrue(
        RequestInputs.requiresStandardInput(
            new HeaderFooterTextSpec(
                TextSourceSpec.inline("left"),
                TextSourceSpec.inline("center"),
                TextSourceSpec.standardInput())));

    Path absoluteFile = Files.createTempFile("gridgrind-source-backed-absolute-", ".txt");
    try (RequestPathAccess access =
        new RequestPathAccess(
            Path.of(""),
            (prefix, suffix) -> Files.createTempFile(prefix, suffix),
            ExecutionInputBindingsFixtureSupport.noPublicationGrant())) {
      assertThrows(
          RequestPathEscapeException.class,
          () ->
              access.materializeRead(
                  absoluteFile.toString(), "test input", "gridgrind-test-", ".txt"));
    }
  }

  @Test
  void rawFormulaResolutionRetainsAnUnresolvedSourceForBatchPreflightCollection()
      throws IOException {
    Path workingDirectory = Files.createTempDirectory("gridgrind-raw-formula-resolution-");
    TextSourceSpec.Utf8File missingSource = TextSourceSpec.utf8File("missing-formula.txt");
    InputResolutionFailures failures = new InputResolutionFailures();
    ExecutionInputBindings bindings =
        ExecutionInputBindingsFixtureSupport.bindings(workingDirectory)
            .collectingInputResolutionFailures(failures);

    assertSame(
        missingSource, SourceBackedPlanResolver.resolveRawFormulaSource(missingSource, bindings));
    assertThrows(InputResolutionBatchException.class, failures::throwIfAny);
  }

  @Test
  void resolveReportsMissingFilesAndUnavailableStandardInput() throws IOException {
    Path workingDirectory = Files.createTempDirectory("gridgrind-source-backed-missing-");
    WorkbookPlan missingFilePlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(new TextSourceSpec.Utf8File("missing.txt"))))));
    InputSourceNotFoundException notFound =
        assertThrows(
            InputSourceNotFoundException.class,
            () ->
                SourceBackedPlanResolver.resolve(
                    missingFilePlan,
                    ExecutionInputBindingsFixtureSupport.bindings(
                        workingDirectory, missingFilePlan)));
    assertEquals("cell text", notFound.inputKind());

    WorkbookPlan standardInputPlan =
        request(
            new WorkbookPlan.WorkbookSource.New(),
            new WorkbookPlan.WorkbookPersistence.None(),
            mutations(
                mutate(
                    new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                    new CellMutationAction.SetCell(
                        new CellValueSpec.Text(new TextSourceSpec.Stdin())))));
    InputSourceUnavailableException unavailable =
        assertThrows(
            InputSourceUnavailableException.class,
            () ->
                SourceBackedPlanResolver.resolve(
                    standardInputPlan,
                    new ExecutionInputBindings(
                        workingDirectory,
                        workingDirectory.resolve("scratch"),
                        ExecutionGrantTestSupport.noPublicationWithStandardInput(
                            List.of("SET_CELL")))));
    assertEquals("cell text", unavailable.inputKind());
  }

  @Test
  void binaryResolutionSupportsBothScopedAndPreparedPathCapabilities() throws Exception {
    Path workingDirectory = Files.createTempDirectory("gridgrind-source-backed-binary-");
    BinarySourceSpec.InlineBase64 inline = new BinarySourceSpec.InlineBase64("AQI=");
    ExecutionInputBindings bindings =
        ExecutionInputBindingsFixtureSupport.bindings(workingDirectory);

    assertEquals(
        inline, SourceBackedPlanResolver.resolveBinarySource(inline, bindings, "picture payload"));

    try (RequestPathAccess access =
        new RequestPathAccess(
            workingDirectory, bindings.tempFileFactory(), bindings.executionGrant())) {
      assertEquals(
          inline,
          SourceBackedPlanResolver.resolveBinarySource(
              inline, bindings.withRequestPathAccess(access), "picture payload"));
    }
  }

  @Test
  void rejectsUnreadableTextSource(@org.junit.jupiter.api.io.TempDir Path workingDirectory)
      throws Exception {
    Path unreadableTextFile = workingDirectory.resolve("unreadable-text.txt");
    Files.writeString(unreadableTextFile, "some text content", StandardCharsets.UTF_8);
    org.junit.jupiter.api.Assumptions.assumeTrue(
        unreadableTextFile.toFile().setReadable(false, false));
    try (var _ =
        (dev.erst.gridgrind.testing.TestCleanup)
            () -> unreadableTextFile.toFile().setReadable(true, false)) {
      org.junit.jupiter.api.Assumptions.assumeFalse(Files.isReadable(unreadableTextFile));
      WorkbookPlan ioTextFailurePlan =
          request(
              new WorkbookPlan.WorkbookSource.New(),
              new WorkbookPlan.WorkbookPersistence.None(),
              mutations(
                  mutate(
                      new CellSelector.ByAddress(new SheetName("Budget"), new CellAddress("A1")),
                      new CellMutationAction.SetCell(
                          new CellValueSpec.Text(
                              TextSourceSpec.utf8File("unreadable-text.txt"))))));
      InputSourceReadException ioTextFailure =
          assertThrows(
              InputSourceReadException.class,
              () ->
                  SourceBackedPlanResolver.resolve(
                      ioTextFailurePlan,
                      ExecutionInputBindingsFixtureSupport.bindings(
                          workingDirectory, ioTextFailurePlan)));
      assertTrue(ioTextFailure.getMessage().contains("Failed to read cell text file"));
    }
  }

  @Test
  void rejectsUnreadablePicturePayload(@org.junit.jupiter.api.io.TempDir Path workingDirectory)
      throws Exception {
    Path unreadableBinaryFile = workingDirectory.resolve("unreadable-binary.bin");
    Files.write(unreadableBinaryFile, new byte[] {1, 2, 3});
    org.junit.jupiter.api.Assumptions.assumeTrue(
        unreadableBinaryFile.toFile().setReadable(false, false));
    try (var _ =
        (dev.erst.gridgrind.testing.TestCleanup)
            () -> unreadableBinaryFile.toFile().setReadable(true, false)) {
      org.junit.jupiter.api.Assumptions.assumeFalse(Files.isReadable(unreadableBinaryFile));
      WorkbookPlan ioBinaryFailurePlan =
          request(
              new WorkbookPlan.WorkbookSource.New(),
              new WorkbookPlan.WorkbookPersistence.None(),
              mutations(
                  mutate(
                      new SheetSelector.ByName(new SheetName("Budget")),
                      new DrawingMutationAction.SetPicture(
                          picture(
                              "Logo",
                              new PictureDataSpec(
                                  ExcelPictureFormat.PNG,
                                  BinarySourceSpec.file("unreadable-binary.bin")),
                              twoCellAnchor(),
                              null)))));
      InputSourceReadException ioBinaryFailure =
          assertThrows(
              InputSourceReadException.class,
              () ->
                  SourceBackedPlanResolver.resolve(
                      ioBinaryFailurePlan,
                      ExecutionInputBindingsFixtureSupport.bindings(
                          workingDirectory, ioBinaryFailurePlan)));
      assertTrue(ioBinaryFailure.getMessage().contains("Failed to read picture payload file"));
    }
  }
}
