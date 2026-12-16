package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;

import dev.erst.gridgrind.core.model.formula.InvalidFormulaInputException;
import dev.erst.gridgrind.core.model.formula.InvalidRawFormulaTextException;
import dev.erst.gridgrind.core.problem.FormulaRequestException;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.InvalidEncodingException;
import dev.erst.gridgrind.core.problem.NumberNotRepresentableException;
import java.util.Optional;
import org.junit.jupiter.api.Test;

/** Guards classification of request-byte decoding failures at the engine boundary. */
class GridGrindProblemCodeClassifierTest {
  @Test
  void mapsInvalidUtf8ToTheDedicatedProtocolProblemCode() {
    assertEquals(
        GridGrindProblemCode.INVALID_ENCODING,
        GridGrindProblemCodeClassifier.codeFor(
            new InvalidEncodingException(
                "Request bytes must be valid UTF-8",
                Optional.empty(),
                Optional.empty(),
                Optional.empty(),
                null)));
  }

  @Test
  void mapsRequestPathFailuresToTheirDedicatedProtocolCodes() {
    assertEquals(
        GridGrindProblemCode.PATH_ESCAPES_ROOT,
        GridGrindProblemCodeClassifier.codeFor(
            new RequestPathEscapeException("path escapes root")));
    assertEquals(
        GridGrindProblemCode.UNSAFE_PATH_ACCESS,
        GridGrindProblemCodeClassifier.codeFor(new UnsafePathAccessException("no safe binding")));
  }

  @Test
  void mapsCheckedAndUncheckedIoAtTheSharedProblemBoundary() {
    var cause = new java.io.IOException("host diagnostic");
    var wrapped =
        new java.io.UncheckedIOException("Failed to create embedded object 'fixture'", cause);
    assertEquals(GridGrindProblemCode.IO_ERROR, GridGrindProblemCodeClassifier.codeFor(cause));
    var recorded = GridGrindProblems.causesFor(wrapped).getFirst();
    assertEquals(GridGrindProblemCode.IO_ERROR, recorded.code());
    assertEquals("Failed to create embedded object 'fixture'", recorded.message());
  }

  @Test
  void mapsLossyNumericTokensToTheDedicatedProtocolCode() {
    assertEquals(
        GridGrindProblemCode.NUMBER_NOT_REPRESENTABLE,
        GridGrindProblemCodeClassifier.codeFor(
            new NumberNotRepresentableException("Use TEXT", "steps[0].action.value.number")));
  }

  @Test
  void mapsBothFormulaInputContractsToTheirOwnedProblemCodes() {
    assertEquals(
        GridGrindProblemCode.INVALID_FORMULA,
        GridGrindProblemCodeClassifier.codeFor(
            new FormulaRequestException(
                GridGrindProblemCode.INVALID_FORMULA,
                "formula must not begin with =",
                Optional.empty(),
                Optional.empty(),
                Optional.empty(),
                null)));
    assertEquals(
        GridGrindProblemCode.INVALID_FORMULA_TEXT,
        GridGrindProblemCodeClassifier.codeFor(
            new FormulaRequestException(
                GridGrindProblemCode.INVALID_FORMULA_TEXT,
                "formula text contains a forbidden XML character",
                Optional.empty(),
                Optional.empty(),
                Optional.empty(),
                null)));
    assertEquals(
        "problemCode must classify formula input",
        org.junit.jupiter.api.Assertions.assertThrows(
                IllegalArgumentException.class,
                () ->
                    new FormulaRequestException(
                        GridGrindProblemCode.IO_ERROR,
                        "not a formula problem",
                        Optional.empty(),
                        Optional.empty(),
                        Optional.empty(),
                        null))
            .getMessage());
    assertEquals(
        GridGrindProblemCode.INVALID_FORMULA,
        GridGrindProblemCodeClassifier.codeFor(
            new InvalidFormulaInputException("formula must not begin with =")));
    assertEquals(
        GridGrindProblemCode.INVALID_FORMULA_TEXT,
        GridGrindProblemCodeClassifier.codeFor(
            new InvalidRawFormulaTextException("formula contains a forbidden XML character")));
  }
}
