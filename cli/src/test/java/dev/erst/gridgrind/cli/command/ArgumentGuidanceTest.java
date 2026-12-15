package dev.erst.gridgrind.cli.command;

import static org.junit.jupiter.api.Assertions.*;

import org.junit.jupiter.api.Test;

/** Host remediation is assembled at the CLI boundary instead of inferred in core. */
class ArgumentGuidanceTest {
  @Test
  void suppliesDifferentCorrectionsForTheSameOption() {
    assertAll(
        () ->
            assertEquals(
                "Remove --execution-root. The request file's directory is already the execution root.",
                resolution("doctor", "--request", "request.json", "--execution-root", ".")),
        () ->
            assertEquals(
                "Provide the explicit directory used to resolve stdin request paths.",
                resolution("doctor", "--request", "-")),
        () ->
            assertEquals(
                "Keep only one occurrence of the duplicated option.",
                resolution("doctor", "--request", "a.json", "--request", "b.json")));
  }

  private static String resolution(String... args) {
    var failure = assertThrows(CliArgumentsException.class, () -> CliArguments.parse(args));
    return CommandErrors.reportFor(args, failure).primaryProblem().resolution();
  }
}
