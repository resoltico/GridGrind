package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.model.formula.InvalidFormulaInputException;
import dev.erst.gridgrind.core.model.formula.InvalidRawFormulaTextException;
import dev.erst.gridgrind.core.problem.FormulaRequestException;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.InvalidEncodingException;
import dev.erst.gridgrind.core.problem.InvalidJsonException;
import dev.erst.gridgrind.core.problem.InvalidRequestException;
import dev.erst.gridgrind.core.problem.InvalidRequestShapeException;
import dev.erst.gridgrind.core.problem.NumberNotRepresentableException;
import dev.erst.gridgrind.engine.backend.xssf.CellNotFoundException;
import dev.erst.gridgrind.engine.backend.xssf.InvalidRangeAddressException;
import dev.erst.gridgrind.engine.backend.xssf.InvalidSigningConfigurationException;
import dev.erst.gridgrind.engine.backend.xssf.InvalidWorkbookPasswordException;
import dev.erst.gridgrind.engine.backend.xssf.NamedRangeNotFoundException;
import dev.erst.gridgrind.engine.backend.xssf.SheetNotFoundException;
import dev.erst.gridgrind.engine.backend.xssf.UnsupportedSourceEncryptionPreservationException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookNotFoundException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookNotOpenableException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookPasswordRequiredException;
import dev.erst.gridgrind.engine.backend.xssf.WorkbookSecurityException;
import dev.erst.gridgrind.engine.formulas.FormulaEvaluationLimitException;
import dev.erst.gridgrind.engine.formulas.InvalidFormulaException;
import dev.erst.gridgrind.engine.formulas.MissingExternalWorkbookException;
import dev.erst.gridgrind.engine.formulas.UnregisteredUserDefinedFunctionException;
import dev.erst.gridgrind.engine.formulas.UnsupportedFormulaConstructException;
import dev.erst.gridgrind.engine.formulas.UnsupportedFormulaException;
import java.io.IOException;
import java.time.DateTimeException;
import java.util.Objects;

/** Maps runtime and protocol exceptions onto public GridGrind problem codes. */
final class GridGrindProblemCodeClassifier {
  private GridGrindProblemCodeClassifier() {}

  static GridGrindProblemCode codeFor(Throwable exception) {
    Objects.requireNonNull(exception, "exception must not be null");
    return switch (exception) {
      case dev.erst.gridgrind.core.problem.InvalidAuthorityException _ ->
          GridGrindProblemCode.INVALID_AUTHORITY;
      case dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException refusal ->
          refusal.issue().problemCode();
      case InvalidEncodingException _ -> GridGrindProblemCode.INVALID_ENCODING;
      case InvalidJsonException _ -> GridGrindProblemCode.INVALID_JSON;
      case NumberNotRepresentableException _ -> GridGrindProblemCode.NUMBER_NOT_REPRESENTABLE;
      case InvalidRequestShapeException _ -> GridGrindProblemCode.INVALID_REQUEST_SHAPE;
      case InvalidRequestException _ -> GridGrindProblemCode.INVALID_REQUEST;
      case RequestPathEscapeException _ -> GridGrindProblemCode.PATH_ESCAPES_ROOT;
      case UnsafePathAccessException _ -> GridGrindProblemCode.UNSAFE_PATH_ACCESS;
      case ExecutionAuthorityDeniedException _ -> GridGrindProblemCode.AUTHORITY_DENIED;
      case AssertionFailedException _ -> GridGrindProblemCode.ASSERTION_FAILED;
      case PreservationFailedException _ -> GridGrindProblemCode.PRESERVATION_FAILED;
      case WorkbookNotFoundException _ -> GridGrindProblemCode.WORKBOOK_NOT_FOUND;
      case SourcePathIsDirectoryException _ -> GridGrindProblemCode.SOURCE_PATH_IS_DIRECTORY;
      case OutputPathIsDirectoryException _ -> GridGrindProblemCode.OUTPUT_PATH_IS_DIRECTORY;
      case OutputPathAlreadyExistsException _ -> GridGrindProblemCode.OUTPUT_PATH_ALREADY_EXISTS;
      case InputSourceNotFoundException _ -> GridGrindProblemCode.INPUT_SOURCE_NOT_FOUND;
      case InputSourceUnavailableException _ -> GridGrindProblemCode.INPUT_SOURCE_UNAVAILABLE;
      case InputSourceReadException _ -> GridGrindProblemCode.INPUT_SOURCE_IO_ERROR;
      case SheetNotFoundException _ -> GridGrindProblemCode.SHEET_NOT_FOUND;
      case NamedRangeNotFoundException _ -> GridGrindProblemCode.NAMED_RANGE_NOT_FOUND;
      case CellNotFoundException _ -> GridGrindProblemCode.CELL_NOT_FOUND;
      case WorkbookNotOpenableException _ -> GridGrindProblemCode.WORKBOOK_NOT_OPENABLE;
      case InvalidRangeAddressException _ -> GridGrindProblemCode.INVALID_RANGE_ADDRESS;
      case FormulaRequestException formula -> formula.problemCode();
      case InvalidFormulaInputException _ -> GridGrindProblemCode.INVALID_FORMULA;
      case InvalidRawFormulaTextException _ -> GridGrindProblemCode.INVALID_FORMULA_TEXT;
      case InvalidFormulaException _ -> GridGrindProblemCode.INVALID_FORMULA;
      case FormulaEvaluationLimitException _ -> GridGrindProblemCode.FORMULA_EVALUATION_LIMIT;
      case OutOfMemoryError _ -> GridGrindProblemCode.HEAP_EXHAUSTED;
      case UnsupportedFormulaConstructException _ ->
          GridGrindProblemCode.UNSUPPORTED_FORMULA_CONSTRUCT;
      case MissingExternalWorkbookException _ -> GridGrindProblemCode.MISSING_EXTERNAL_WORKBOOK;
      case UnregisteredUserDefinedFunctionException _ ->
          GridGrindProblemCode.UNREGISTERED_USER_DEFINED_FUNCTION;
      case UnsupportedFormulaException _ -> GridGrindProblemCode.UNSUPPORTED_FORMULA;
      case WorkbookPasswordRequiredException _ -> GridGrindProblemCode.WORKBOOK_PASSWORD_REQUIRED;
      case InvalidWorkbookPasswordException _ -> GridGrindProblemCode.INVALID_WORKBOOK_PASSWORD;
      case EncryptionSourceNotEncryptedException _ ->
          GridGrindProblemCode.ENCRYPTION_SOURCE_NOT_ENCRYPTED;
      case UnsupportedSourceEncryptionPreservationException _ ->
          GridGrindProblemCode.ENCRYPTION_SOURCE_NOT_PRESERVABLE;
      case InvalidSigningConfigurationException _ ->
          GridGrindProblemCode.INVALID_SIGNING_CONFIGURATION;
      case WorkbookSecurityException _ -> GridGrindProblemCode.WORKBOOK_SECURITY_ERROR;
      case SnapshotDigestMismatchException _ -> GridGrindProblemCode.SOURCE_DIGEST_MISMATCH;
      case DestinationPreconditionException _ ->
          GridGrindProblemCode.DESTINATION_PRECONDITION_FAILED;
      case WorkbookPublicationException publication -> publicationCode(publication);
      case IOException _, java.io.UncheckedIOException _ -> GridGrindProblemCode.IO_ERROR;
      case IllegalArgumentException _ -> GridGrindProblemCode.INVALID_REQUEST;
      case DateTimeException _ -> GridGrindProblemCode.INVALID_REQUEST;
      default -> GridGrindProblemCode.INTERNAL_ERROR;
    };
  }

  private static GridGrindProblemCode publicationCode(WorkbookPublicationException publication) {
    if (publication.publication()
        instanceof
        dev.erst.gridgrind.core.result.WorkbookResultPersistence.PublicationOutcome.Uncertain) {
      return GridGrindProblemCode.PUBLICATION_UNCERTAIN;
    }
    return switch (Objects.requireNonNull(publication.getCause())) {
      case SnapshotDigestMismatchException _ -> GridGrindProblemCode.SOURCE_DIGEST_MISMATCH;
      case DestinationPreconditionException _ ->
          GridGrindProblemCode.DESTINATION_PRECONDITION_FAILED;
      case DestinationWriterBusyException _ -> GridGrindProblemCode.DESTINATION_BUSY;
      case DestinationPublicationRefusedException _ -> GridGrindProblemCode.DESTINATION_UNAVAILABLE;
      default -> GridGrindProblemCode.IO_ERROR;
    };
  }
}
