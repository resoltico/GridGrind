package dev.erst.gridgrind.core.problem;

import dev.erst.gridgrind.core.metadata.CatalogType;
import dev.erst.gridgrind.core.source.SecretLineEnding;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.vocabulary.StepId;
import dev.erst.gridgrind.core.vocabulary.TextValidation;
import java.util.Objects;

/** One non-fatal request warning with a truthful step or request-path location. */
@CatalogType(
    id = "RequestWarning",
    summary = "Non-fatal authored-plan warning surfaced at the response root.",
    displayOrder = 8)
public record RequestWarning(
    GridGrindWarningCode code, RequestWarningLocation location, String message) {
  public RequestWarning {
    Objects.requireNonNull(code, "code must not be null");
    Objects.requireNonNull(location, "location must not be null");
    message = TextValidation.requireNonBlank(message, "message");
  }

  /** Creates a warning attached to one authored workbook step. */
  public RequestWarning(
      GridGrindWarningCode code, int stepIndex, StepId stepId, String stepType, String message) {
    this(code, new RequestWarningLocation.Step(stepIndex, stepId, stepType), message);
  }

  /** Creates the portability warning for one contained absolute request-owned path. */
  public static RequestWarning nonPortableAbsolutePath(String path, String pathRole) {
    return new RequestWarning(
        GridGrindWarningCode.NON_PORTABLE_ABSOLUTE_PATH,
        new RequestWarningLocation.RequestPath(path, pathRole),
        "Absolute request-owned paths are portable only when the same execution-root layout exists:"
            + " "
            + path);
  }

  /** Reports that optional progress delivery was disabled after its first runtime failure. */
  public static RequestWarning progressSinkFailed() {
    return new RequestWarning(
        GridGrindWarningCode.PROGRESS_SINK_FAILED,
        new RequestWarningLocation.Execution(),
        "Progress delivery failed and was disabled; workbook execution continued.");
  }

  /** Creates the warning for one accepted leading UTF-8 byte-order mark. */
  public static RequestWarning utf8BomIgnored() {
    return new RequestWarning(
        GridGrindWarningCode.UTF8_BOM_IGNORED,
        new RequestWarningLocation.RequestByteOffset(0),
        "Ignored one leading UTF-8 byte-order mark.");
  }

  /** Creates the doctor warning for a referenced secret file ending with CR or LF. */
  public static RequestWarning secretTrailingLineBreak(SecretReference reference) {
    return new RequestWarning(
        GridGrindWarningCode.SECRET_TRAILING_LINE_BREAK,
        new RequestWarningLocation.Execution(),
        SecretLineEnding.message(reference.id()));
  }

  /** Creates the warning for a formula that statically references its own cell. */
  public static RequestWarning directSelfReference(
      int stepIndex, StepId stepId, String stepType, String sheet, String address) {
    return new RequestWarning(
        GridGrindWarningCode.DIRECT_SELF_REFERENCE,
        stepIndex,
        stepId,
        stepType,
        ("Formula directly references its own cell %s!%s. This check leaves defined names,"
                + " INDIRECT and OFFSET targets, and 3D ranges spanning worksheets unresolved."
                + " Structured table references can prevent inspection of the entire formula.")
            .formatted(sheet, address));
  }
}
