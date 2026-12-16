package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.*;

import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import java.util.Optional;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

/** Exercises the adopted command grammar and its input/output ownership boundaries. */
class CliArgumentsTest {
  @TempDir Path temp;

  @Test
  void refusedMaterializationCannotWriteAnAuthoredResponseFile() {
    assertTrue(
        CliArguments.failureResponsePath(
                new String[] {
                  "recipe",
                  "materialize",
                  "BUDGET",
                  "--workspace",
                  "out",
                  "--response",
                  "result.json"
                })
            .isEmpty());
  }

  @ParameterizedTest
  @ValueSource(strings = {"--help", "-h", "--request"})
  void responseReportsOptionTokensAsMissingValues(String option) {
    CliArgumentsException failure =
        assertThrows(
            CliArgumentsException.class,
            () -> CliArguments.parse(new String[] {"version", "--response", option}));
    assertEquals("--response", failure.argument());
    assertEquals(ArgumentFailure.MISSING_VALUE, failure.failure());
    assertTrue(failure.responsePath().isEmpty());
  }

  @ParameterizedTest
  @ValueSource(ints = {1, 3})
  void unknownOptionKeepsAValidatedResponseRegardlessOfPosition(int unknownOptionIndex) {
    Path response = temp.resolve("out.json");
    var args = new java.util.ArrayList<>(List.of("version", "--response", response.toString()));
    args.add(unknownOptionIndex, "--bogus");
    var failure =
        assertThrows(
            CliArgumentsException.class, () -> CliArguments.parse(args.toArray(String[]::new)));
    assertEquals("--bogus", failure.argument());
    assertEquals(response, failure.responsePath().orElseThrow());
  }

  @Test
  void missingRequestBeforeAnOptionCannotAuthorizeTheResponsePath() {
    Path response = temp.resolve("out.json");
    var failure =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {
                      "run", "--request", "--grant", "g.json", "--response", response.toString()
                    }));
    assertEquals("--request", failure.argument());
    assertEquals(ArgumentFailure.MISSING_VALUE, failure.failure());
    assertTrue(failure.responsePath().isEmpty());
  }

  @Test
  void startupFallbackKeepsOnlyReadIndependentResponsePaths() {
    String[] execution = {"run", "--request", "-", "--execution-root", ".", "--grant", "g.json"};
    String[] doctor = {"doctor", "--request", "request.json"};
    String[] derivedGrant = {"template", "grant", "--for", "request.json"};
    String[] malformedGrant = {"template", "grant", "--for"};
    String[] assignedGrant = {"template", "grant", "--for=request.json"};
    for (String[] args : List.of(execution, doctor, derivedGrant, malformedGrant, assignedGrant)) {
      var invocation = new java.util.ArrayList<>(List.of(args));
      invocation.addAll(List.of("--response", "out.json"));
      assertTrue(
          CliArguments.failureResponsePath(invocation.toArray(String[]::new)).isEmpty(),
          () -> invocation.toString());
    }
    assertEquals(
        Optional.of(Path.of("out.json")),
        CliArguments.failureResponsePath(
            new String[] {"template", "grant", "--response", "out.json"}));
    assertEquals(
        Optional.of(Path.of("out.json")),
        CliArguments.failureResponsePath(
            new String[] {"version", "--bogus", "--response", "out.json"}));
  }

  @ParameterizedTest
  @ValueSource(ints = {1, 3})
  void assignedResponseOptionCannotRouteARefusalToAnotherResponse(int assignedOptionIndex) {
    var args =
        new java.util.ArrayList<>(
            List.of("version", "--response", temp.resolve("out.json").toString()));
    args.add(assignedOptionIndex, "--response=bad.json");
    var failure =
        assertThrows(
            CliArgumentsException.class, () -> CliArguments.parse(args.toArray(String[]::new)));
    assertTrue(failure.getMessage().contains("Use a space"));
    assertTrue(failure.responsePath().isEmpty());
  }

  @ParameterizedTest
  @ValueSource(strings = {"--request=out.json", "--request", "--request --unrecognized"})
  void uncertainRequestSpellingPreventsResponseRouting(String malformed) {
    var args = new java.util.ArrayList<>(List.of("run", "--response", "out.json"));
    args.addAll(List.of(malformed.split(" ")));
    var failure =
        assertThrows(
            CliArgumentsException.class, () -> CliArguments.parse(args.toArray(String[]::new)));
    assertTrue(failure.responsePath().isEmpty());
  }

  @ParameterizedTest
  @ValueSource(strings = {" ", "\0bad"})
  void unusableRequestValuePreventsResponseRouting(String malformed) {
    var failure =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {
                      "run", "--bogus", "--request", malformed, "--response", "out.json"
                    }));
    assertEquals("--bogus", failure.argument());
    assertTrue(failure.responsePath().isEmpty());
  }

  @Test
  void duplicateRequestCannotCreateTheFileNamedByTheRefusedValue() {
    var failure =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {
                      "run",
                      "--request",
                      "other.json",
                      "--request",
                      "out.json",
                      "--response",
                      "out.json"
                    }));
    assertEquals(ArgumentFailure.DUPLICATE_OPTION, failure.failure());
    assertTrue(failure.responsePath().isEmpty());
  }

  @Test
  void unrelatedRefusalCannotRouteToTheRequestPath() {
    var failure =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {
                      "run",
                      "--bogus",
                      "--response",
                      "request.json",
                      "--request",
                      "a/../request.json"
                    }));
    assertEquals("--bogus", failure.argument());
    assertTrue(failure.responsePath().isEmpty());
  }

  @Test
  void missingOutputAndScratchParentsAreRefusedWithoutCreation() {
    Path absent = temp.resolve("absent");
    assertThrows(
        CliArgumentsException.class,
        () ->
            CliArguments.parse(
                new String[] {
                  "schema", "request", "--response", absent.resolve("result.json").toString()
                }));
    assertThrows(
        CliArgumentsException.class,
        () ->
            CliArguments.parse(
                new String[] {
                  "doctor", "--request", "request.json", "--temp-root", absent.toString()
                }));
    assertFalse(Files.exists(absent));
  }

  @Test
  void refusesAResponsePathWithoutAFileName() {
    var failure =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {"schema", "request", "--response", temp.getRoot().toString()}));
    assertTrue(failure.getMessage().contains("must name a file"));
  }

  @Test
  void malformedHelpAndAssignedOptionGetActionableHints() {
    assertTrue(
        assertThrows(CliArgumentsException.class, () -> CliArguments.parse(new String[] {"/?"}))
            .getMessage()
            .contains("gridgrind help"));
    assertTrue(
        assertThrows(
                CliArgumentsException.class,
                () ->
                    CliArguments.parse(
                        new String[] {"schema", "request", "--response=result.json"}))
            .getMessage()
            .contains("Use a space"));
  }

  @ParameterizedTest
  @ValueSource(strings = {"NUL", "CON.xlsx", "CON ", "com1.txt", "LPT9", "COM¹", "CONIN$"})
  void windowsDeviceNamesAreRefusedBeforeOutput(String name) {
    org.junit.jupiter.api.Assumptions.assumeTrue(
        System.getProperty("os.name").startsWith("Windows"));
    var failure =
        assertThrows(
            CliArgumentsException.class,
            () -> CliArguments.parse(new String[] {"schema", "request", "--response", name}));
    assertTrue(failure.getMessage().contains("must not name a Windows device"));
  }

  @Test
  void parsesEachCommandWithoutFlagAliases() {
    assertInstanceOf(CliCommand.Help.class, CliArguments.parse(new String[] {"help"}));
    assertInstanceOf(CliCommand.Version.class, CliArguments.parse(new String[] {"version"}));
    assertInstanceOf(CliCommand.License.class, CliArguments.parse(new String[] {"license"}));
    assertInstanceOf(
        CliCommand.TemplateRequest.class, CliArguments.parse(new String[] {"template", "request"}));
    assertInstanceOf(
        CliCommand.TemplateGrant.class, CliArguments.parse(new String[] {"template", "grant"}));
    assertInstanceOf(
        CliCommand.RecipeList.class, CliArguments.parse(new String[] {"recipe", "list"}));
    assertInstanceOf(
        CliCommand.RecipeShow.class, CliArguments.parse(new String[] {"recipe", "show", "BUDGET"}));
    assertInstanceOf(
        CliCommand.RecipeMatch.class,
        CliArguments.parse(new String[] {"recipe", "match", "pivot chart"}));
    assertInstanceOf(CliCommand.CatalogIndex.class, CliArguments.parse(new String[] {"catalog"}));
    assertInstanceOf(
        CliCommand.CatalogSearch.class,
        CliArguments.parse(new String[] {"catalog", "search", "chart"}));
    assertInstanceOf(
        CliCommand.CatalogShow.class,
        CliArguments.parse(new String[] {"catalog", "show", "mutationActionTypes:SET_CELL"}));
    assertInstanceOf(
        CliCommand.Doctor.class,
        CliArguments.parse(new String[] {"doctor", "--request", "request.json"}));
  }

  @ParameterizedTest
  @ValueSource(strings = {"request", "grant", "response"})
  void parsesEachExchangedSchemaDocument(String document) {
    var command =
        assertInstanceOf(
            CliCommand.Schema.class, CliArguments.parse(new String[] {"schema", document}));
    assertEquals(document, command.document().name().toLowerCase(java.util.Locale.ROOT));
  }

  @Test
  void recipeDetailsAreAnExplicitViewOfTheSamePublishedRecipe() {
    var command =
        assertInstanceOf(
            CliCommand.RecipeShow.class,
            CliArguments.parse(new String[] {"recipe", "show", "CUSTOM_XML", "--details"}));
    assertTrue(command.details());
    assertThrows(
        CliArgumentsException.class,
        () -> CliArguments.parse(new String[] {"recipe", "list", "--details"}));
  }

  @Test
  void runRequiresExplicitRequestAndAuthority() {
    var command =
        assertInstanceOf(
            CliCommand.Run.class,
            CliArguments.parse(
                new String[] {
                  "run",
                  "--request",
                  "request.json",
                  "--grant",
                  "grant.json",
                  "--response",
                  "response.json"
                }));
    assertEquals(Path.of("request.json"), command.requestPath().orElseThrow());
    assertEquals(Path.of("grant.json"), command.grantPath().orElseThrow());
    assertThrows(
        CliArgumentsException.class,
        () -> CliArguments.parse(new String[] {"run", "--request", "request.json"}));
    assertThrows(
        CliArgumentsException.class,
        () -> CliArguments.parse(new String[] {"run", "--grant", "grant.json"}));
  }

  @ParameterizedTest
  @ValueSource(strings = {"--help", "-h"})
  void conventionalPrimaryHelpSelectsTheSameInvocation(String token) {
    assertEquals(
        CliArguments.parseInvocation(new String[] {"help", "protocol", "--format", "structured"}),
        CliArguments.parseInvocation(new String[] {token, "protocol", "--format", "structured"}));
  }

  @Test
  void conventionalPrimaryVersionSelectsTheSameInvocation() {
    assertEquals(
        CliArguments.parseInvocation(new String[] {"version", "--format", "structured"}),
        CliArguments.parseInvocation(new String[] {"--version", "--format", "structured"}));
  }

  @ParameterizedTest
  @ValueSource(
      strings = {"-V", "-v", "--doctor-request", "--print-recipe", "--print-protocol-catalog"})
  void rejectsUnsupportedPrimaryFlags(String token) {
    var failure =
        assertThrows(CliArgumentsException.class, () -> CliArguments.parse(new String[] {token}));
    assertTrue(failure.getMessage().startsWith("Unknown command: "));
  }

  @Test
  void helpOptionsSelectTheCurrentCommandWithoutValidatingItsOperands() {
    assertEquals(
        CliArguments.parse(new String[] {"help", "template"}),
        CliArguments.parse(new String[] {"template", "grant", "--help"}));
    assertEquals(
        CliArguments.parse(new String[] {"help", "run"}),
        CliArguments.parse(new String[] {"run", "-h"}));
  }

  @Test
  void helpInAnOptionValuePositionIsStillAMissingValue() {
    assertEquals(
        "Missing value for --response",
        assertThrows(
                CliArgumentsException.class,
                () -> CliArguments.parse(new String[] {"run", "--response", "--help"}))
            .getMessage());
  }

  @Test
  void refusesUnknownHelpTopics() {
    assertEquals(
        "Choose overview, protocol, guidance, or a command name for help.",
        assertThrows(
                CliArgumentsException.class,
                () -> CliArguments.parse(new String[] {"help", "unknown"}))
            .getMessage());
  }

  @Test
  void rejectsDuplicateUnknownAndInapplicableOptions() {
    for (String[] args :
        List.of(
            new String[] {"schema", "request", "--response", "a.json", "--response", "b.json"},
            new String[] {"schema", "request", "--request", "input.json"},
            new String[] {"recipe", "list", "--lookup", "BUDGET"},
            new String[] {
              "run", "--request", "r.json", "--grant", "g.json", "--pretty", "--pretty"
            },
            new String[] {"help", "--response"},
            new String[] {"template", "response"},
            new String[] {"catalog", "show"},
            new String[] {"recipe", "show", ""})) {
      assertThrows(
          CliArgumentsException.class,
          () -> CliArguments.parse(args),
          java.util.Arrays.toString(args));
    }
  }

  @Test
  void stdinUsesAnExplicitRootAndCannotConsumeGrantOrResponseStdin() {
    assertThrows(
        CliArgumentsException.class,
        () -> CliArguments.parse(new String[] {"run", "--request", "-", "--grant", "grant.json"}));
    var command =
        assertInstanceOf(
            CliCommand.Run.class,
            CliArguments.parse(
                new String[] {
                  "run", "--request", "-", "--execution-root", "workspace", "--grant", "grant.json"
                }));
    assertEquals(Path.of("workspace"), command.executionRootPath().orElseThrow());
    assertThrows(
        CliArgumentsException.class,
        () ->
            CliArguments.parse(new String[] {"run", "--request", "request.json", "--grant", "-"}));
    assertThrows(
        CliArgumentsException.class,
        () -> CliArguments.parse(new String[] {"schema", "request", "--response", "-"}));
  }

  @Test
  void responseRefusalProtectsGrantProviderAndTemplateInputPaths(@TempDir Path temp) {
    for (String[] args :
        List.of(
            new String[] {
              "run", "--request", "r.json", "--grant", "./out.json", "--response", "out.json"
            },
            new String[] {
              "doctor",
              "--request",
              "r.json",
              "--secrets-provider",
              "./out.json",
              "--response",
              "out.json"
            },
            new String[] {
              "template", "grant", "--bogus", "--for", "./out.json", "--response", "out.json"
            },
            new String[] {
              "template", "grant", "--for", "out.json", "--response", "out.json", "--bogus"
            },
            new String[] {"template", "grant", "--for=out.json", "--response", "out.json"},
            new String[] {
              "template",
              "grant",
              "--for",
              "other.json",
              "--for",
              "out.json",
              "--response",
              "out.json"
            })) {
      var refusal =
          assertThrows(
              CliArgumentsException.class,
              () -> CliArguments.parse(args),
              java.util.Arrays.toString(args));
      assertTrue(refusal.responsePath().isEmpty(), java.util.Arrays.toString(args));
    }
    var distinct =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {
                      "template", "grant", "--bogus", "--for", "in.json", "--response", "out.json"
                    }));
    assertTrue(distinct.responsePath().isEmpty());
    var reordered =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {
                      "template",
                      "--for",
                      "other.json",
                      "--for",
                      "out.json",
                      "--response",
                      "out.json",
                      "grant"
                    }));
    assertTrue(reordered.responsePath().isEmpty());
    var missingScratch =
        assertThrows(
            CliArgumentsException.class,
            () ->
                CliArguments.parse(
                    new String[] {
                      "doctor",
                      "--request",
                      "r.json",
                      "--temp-root",
                      temp.resolve("missing-scratch-parent").toString(),
                      "--response",
                      "out.json"
                    }));
    assertTrue(missingScratch.responsePath().isEmpty());
  }

  @Test
  void responseCannotReplaceTheRequestThroughEquivalentPathSpellings() {
    assertThrows(
        CliArgumentsException.class,
        () ->
            CliArguments.parse(
                new String[] {
                  "run",
                  "--request",
                  "request.json",
                  "--grant",
                  "grant.json",
                  "--response",
                  "request.json"
                }));
    assertThrows(
        CliArgumentsException.class,
        () ->
            CliArguments.parse(
                new String[] {
                  "run",
                  "--request",
                  "folder/../request.json",
                  "--grant",
                  "grant.json",
                  "--response",
                  "request.json"
                }));
  }

  @Test
  void materializationHasOneNewWorkspaceAndNoSeparateResponseTransport() {
    var command =
        assertInstanceOf(
            CliCommand.RecipeMaterialize.class,
            CliArguments.parse(
                new String[] {
                  "recipe", "materialize", "AUDIT_EXISTING_WORKBOOK", "--workspace", "workspace"
                }));
    assertEquals(Path.of("workspace"), command.workspacePath());
    assertThrows(
        CliArgumentsException.class,
        () -> CliArguments.parse(new String[] {"recipe", "materialize", "BUDGET"}));
    assertThrows(
        CliArgumentsException.class,
        () ->
            CliArguments.parse(
                new String[] {
                  "recipe",
                  "materialize",
                  "BUDGET",
                  "--workspace",
                  "workspace",
                  "--response",
                  "r.json"
                }));
  }

  @Test
  void formattingIsAHostOutputChoiceWithNoSecondCommand() {
    var invocation =
        CliArguments.parseInvocation(
            new String[] {"help", "protocol", "--format", "structured", "--pretty"});
    assertEquals(CliOutputFormat.STRUCTURED, invocation.outputFormat().orElseThrow());
    assertTrue(invocation.prettyJson());
    assertEquals(
        CliCommand.HelpTopic.PROTOCOL,
        assertInstanceOf(CliCommand.Help.class, invocation.command()).topic());
    assertThrows(
        CliArgumentsException.class,
        () -> CliArguments.parse(new String[] {"schema", "request", "--format", "text"}));
    assertEquals(
        CliCommand.HelpTopic.VERSION,
        assertInstanceOf(
                CliCommand.Help.class, CliArguments.parse(new String[] {"help", "version"}))
            .topic());
  }
}
