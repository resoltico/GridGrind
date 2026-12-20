package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.GridGrindProblemDetail;
import dev.erst.gridgrind.core.problem.GridGrindRequestProblemSupport;
import dev.erst.gridgrind.core.problem.PayloadException;
import dev.erst.gridgrind.core.problem.PayloadLocation;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.RequestProblemSource;
import dev.erst.gridgrind.core.source.SecretLineEnding;
import dev.erst.gridgrind.engine.backend.xssf.InvalidWorkbookPasswordException;
import dev.erst.gridgrind.engine.formulas.ArrayFormulaStructureException;
import java.nio.file.FileAlreadyExistsException;
import java.util.ArrayList;
import java.util.Collections;
import java.util.IdentityHashMap;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/**
 * Centralized problem construction and exception classification for protocol and transport
 * failures.
 */
public final class GridGrindProblems {
  private GridGrindProblems() {}

  /** Builds a fully populated problem from a classified exception. */
  public static GridGrindProblemDetail.Problem fromException(
      Throwable exception, dev.erst.gridgrind.core.problem.ProblemContext context) {
    Objects.requireNonNull(exception, "exception must not be null");
    Objects.requireNonNull(context, "context must not be null");
    GridGrindProblemCode code = codeFor(exception);
    String publicMessage = publicMessageFor(code, exception, context);
    return problem(
        code,
        publicMessage,
        enrichContext(context, exception),
        causesFor(exception, context.type(), publicMessage),
        exception);
  }

  /** Builds a fully populated problem from an explicit code and message. */
  public static GridGrindProblemDetail.Problem problem(
      GridGrindProblemCode code,
      String message,
      dev.erst.gridgrind.core.problem.ProblemContext context,
      @Nullable Throwable cause) {
    Objects.requireNonNull(context, "context must not be null");
    if (code == GridGrindProblemCode.INTERNAL_ERROR && cause != null) {
      return problem(
          code,
          code.title(),
          context,
          List.of(causeFor(cause, code, code.title(), context.type())),
          null);
    }
    String publicMessage =
        code == GridGrindProblemCode.INTERNAL_ERROR
            ? code.title()
            : Objects.requireNonNull(message);
    return problem(
        code,
        publicMessage,
        context,
        causesFor(
            cause,
            context.type(),
            cause == null ? publicMessage : publicMessageFor(codeFor(cause), cause, context)),
        cause);
  }

  /**
   * Builds a fully populated problem from an explicit code, message, and already-structured causes.
   */
  public static GridGrindProblemDetail.Problem problem(
      GridGrindProblemCode code,
      String message,
      dev.erst.gridgrind.core.problem.ProblemContext context,
      List<GridGrindProblemDetail.ProblemCause> causes) {
    return problem(code, message, context, causes, null);
  }

  private static GridGrindProblemDetail.Problem problem(
      GridGrindProblemCode code,
      String message,
      dev.erst.gridgrind.core.problem.ProblemContext context,
      List<GridGrindProblemDetail.ProblemCause> causes,
      @Nullable Throwable source) {
    Objects.requireNonNull(code, "code must not be null");
    Objects.requireNonNull(context, "context must not be null");
    return new GridGrindProblemDetail.Problem(
        code,
        code.category(),
        code.recovery(),
        code.title(),
        Objects.requireNonNull(message, "message must not be null"),
        resolutionFor(code, message, context, source),
        context,
        List.copyOf(Objects.requireNonNull(causes, "causes must not be null")));
  }

  private static String resolutionFor(
      GridGrindProblemCode code,
      String message,
      dev.erst.gridgrind.core.problem.ProblemContext context,
      @Nullable Throwable source) {
    if (source instanceof ArrayFormulaStructureException array) {
      return array.resolution();
    }
    if (source
        instanceof dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException refusal) {
      return refusal.issue().resolutionFor(message, context);
    }
    if (source instanceof RequestProblemSource requestProblemSource) {
      return GridGrindRequestProblemSupport.resolution(
          requestProblemSource.requestProblem(), context);
    }
    return code.resolutionFor(message, context);
  }

  /** Appends an extra structured cause while preserving the primary classified problem. */
  public static GridGrindProblemDetail.Problem appendCause(
      GridGrindProblemDetail.Problem problem, GridGrindProblemDetail.ProblemCause cause) {
    return Objects.requireNonNull(problem, "problem must not be null").withCause(cause);
  }

  /** Converts an exception into one supplemental cause entry for secondary-failure reporting. */
  public static GridGrindProblemDetail.ProblemCause supplementalCause(
      String stage, Throwable exception, String messagePrefix) {
    Objects.requireNonNull(stage, "stage must not be null");
    Objects.requireNonNull(exception, "exception must not be null");
    GridGrindProblemCode code = codeFor(exception);
    String publicMessage = publicMessageFor(code, exception);
    String message =
        messagePrefix == null || messagePrefix.isBlank()
            ? publicMessage
            : messagePrefix + ": " + publicMessage;
    return causeFor(exception, code, message, stage);
  }

  /** Converts an already-built problem into a synthetic cause entry for fallback reporting. */
  public static GridGrindProblemDetail.ProblemCause problemCause(
      GridGrindProblemDetail.Problem problem) {
    return Objects.requireNonNull(problem, "problem must not be null").asCause();
  }

  static GridGrindProblemCode codeFor(Throwable exception) {
    return GridGrindProblemCodeClassifier.codeFor(exception);
  }

  static String messageFor(Throwable exception) {
    Objects.requireNonNull(exception, "exception must not be null");
    String message = exception.getMessage();
    return message == null || message.isBlank() ? simpleName(exception) : message;
  }

  static String messageFor(
      Throwable exception, dev.erst.gridgrind.core.problem.ProblemContext context) {
    Objects.requireNonNull(exception, "exception must not be null");
    Objects.requireNonNull(context, "context must not be null");
    if (context instanceof ProblemContext.PersistWorkbook
        && exception
            instanceof
            dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException refusal) {
      return refusal.messageWithPartField();
    }
    if (exception instanceof FileAlreadyExistsException) {
      if (context instanceof ProblemContext.PersistWorkbook persistWorkbook) {
        return persistWorkbook
            .persistencePath()
            .map(persistencePath ->
                "Could not write workbook to "
                    + persistencePath
                    + ": already exists; SAVE_AS.ifExists=REJECT requires a new"
                    + " destination path. Approve an existing destination digest to use"
                    + " ifExists=REPLACE_EXISTING.")
            .orElseGet(() -> messageFor(exception));
      }
      return messageFor(exception);
    }
    return messageFor(exception);
  }

  private static String publicMessageFor(
      GridGrindProblemCode code,
      Throwable exception,
      dev.erst.gridgrind.core.problem.ProblemContext context) {
    return code == GridGrindProblemCode.INTERNAL_ERROR
            || code == GridGrindProblemCode.HEAP_EXHAUSTED
            || (code == GridGrindProblemCode.WORKBOOK_NOT_OPENABLE
                && !(exception
                    instanceof
                    dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException))
        ? code.title()
        : messageFor(exception, context);
  }

  private static String publicMessageFor(GridGrindProblemCode code, Throwable exception) {
    return code == GridGrindProblemCode.INTERNAL_ERROR
            || code == GridGrindProblemCode.HEAP_EXHAUSTED
            || (code == GridGrindProblemCode.WORKBOOK_NOT_OPENABLE
                && !(exception
                    instanceof
                    dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException))
        ? code.title()
        : messageFor(exception);
  }

  /**
   * Returns the public diagnostic entries for one failure without exposing raw throwable internals.
   */
  static List<GridGrindProblemDetail.ProblemCause> causesFor(Throwable exception) {
    if (exception == null) {
      return List.of();
    }
    GridGrindProblemCode code = codeFor(exception);
    return causesFor(exception, "EXECUTE_REQUEST", publicMessageFor(code, exception));
  }

  private static List<GridGrindProblemDetail.ProblemCause> causesFor(
      @Nullable Throwable exception, String stage, String publicMessage) {
    if (exception == null) {
      return List.of();
    }
    var primary = causeFor(exception, codeFor(exception), publicMessage, stage);
    if (exception instanceof InvalidWorkbookPasswordException password
        && password.trailingLineBreakReferenceId().isPresent()) {
      return List.of(
          primary,
          new GridGrindProblemDetail.ProblemCause(
              GridGrindProblemCode.INVALID_WORKBOOK_PASSWORD,
              SecretLineEnding.message(password.trailingLineBreakReferenceId().orElseThrow()),
              stage));
    }
    return List.of(primary);
  }

  private static GridGrindProblemDetail.ProblemCause causeFor(
      Throwable exception, GridGrindProblemCode code, String message, String stage) {
    if (code != GridGrindProblemCode.INTERNAL_ERROR) {
      return new GridGrindProblemDetail.ProblemCause(code, message, stage);
    }
    Throwable innermost = exception;
    var seen = Collections.newSetFromMap(new IdentityHashMap<Throwable, Boolean>());
    var chain = new ArrayList<Throwable>();
    while (seen.add(innermost)) {
      chain.add(innermost);
      if (innermost.getCause() == null) break;
      innermost = innermost.getCause();
    }
    Optional<String> frame = Optional.empty();
    for (int index = chain.size() - 1; index >= 0 && frame.isEmpty(); index--) {
      for (StackTraceElement element : chain.get(index).getStackTrace()) {
        if (element.getClassName().startsWith("dev.erst.gridgrind.")) {
          frame = Optional.of(element.getClassName() + "#" + element.getMethodName());
          break;
        }
      }
    }
    if (frame.isEmpty()) frame = Optional.of(GridGrindProblems.class.getName() + "#causeFor");
    return new GridGrindProblemDetail.ProblemCause(
        code, message, stage, Optional.of(innermost.getClass().getName()), frame);
  }

  private static String simpleName(Throwable exception) {
    String simpleName = exception.getClass().getSimpleName();
    return simpleName.isBlank() ? exception.getClass().getName() : simpleName;
  }

  /**
   * Enriches the problem context with exception-specific fields when the exception type and context
   * type are paired for request-intake failures (e.g., PayloadException in a ReadRequest or
   * BindRequest context).
   */
  static dev.erst.gridgrind.core.problem.ProblemContext enrichContext(
      dev.erst.gridgrind.core.problem.ProblemContext context, Throwable exception) {
    if (exception instanceof ArrayFormulaStructureException array) {
      return arrayContext(context, array);
    }
    return switch (context) {
      case dev.erst.gridgrind.core.problem.ProblemContext.ReadRequest rc -> {
        if (exception instanceof PayloadException pe) {
          yield rc.withJson(jsonLocationFor(pe));
        }
        yield context;
      }
      case dev.erst.gridgrind.core.problem.ProblemContext.ReadAuthority authority ->
          exception instanceof dev.erst.gridgrind.core.problem.InvalidAuthorityException refusal
              ? new ProblemContext.ReadAuthority(
                  authority.authorityPath(), refusal.documentLocation())
              : context;
      case dev.erst.gridgrind.core.problem.ProblemContext.BindRequest bc -> {
        if (exception instanceof PayloadException pe) {
          yield bc.withJson(jsonLocationFor(pe));
        }
        yield context;
      }
      case dev.erst.gridgrind.core.problem.ProblemContext.ExecuteCalculation executeCalculation ->
          exception instanceof Exception resolved
              ? executeCalculation.withLocation(ExecutionDiagnosticFields.locationFor(resolved))
              : context;
      case dev.erst.gridgrind.core.problem.ProblemContext.ExecuteStep executeStep ->
          exception instanceof Exception resolved
              ? executeStep.withLocation(ExecutionDiagnosticFields.locationFor(resolved))
              : context;
      case dev.erst.gridgrind.core.problem.ProblemContext.ParseArguments _ -> context;
      case dev.erst.gridgrind.core.problem.HostContext _ -> context;
      case dev.erst.gridgrind.core.problem.ProblemContext.ValidateRequest _ -> context;
      case dev.erst.gridgrind.core.problem.ProblemContext.ValidateStep _ -> context;
      case dev.erst.gridgrind.core.problem.ProblemContext.ResolveInputs _ -> context;
      case dev.erst.gridgrind.core.problem.ProblemContext.OpenWorkbook open ->
          exception
                  instanceof
                  dev.erst.gridgrind.engine.backend.xssf.WorkbookContentRefusalException refusal
              ? refusal.location().map(open::withContent).orElse(open)
              : context;
      case dev.erst.gridgrind.core.problem.ProblemContext.PersistWorkbook _ -> context;
      case dev.erst.gridgrind.core.problem.ProblemContext.ExecuteRequest _ -> context;
      case dev.erst.gridgrind.core.problem.ProblemContext.WriteResponse _ -> context;
    };
  }

  private static ProblemContext arrayContext(
      ProblemContext context, ArrayFormulaStructureException failure) {
    var location = ExecutionDiagnosticFields.locationFor(failure);
    return switch (context) {
      case ProblemContext.ExecuteStep step ->
          new ProblemContext.ExecuteStep(
              step.request(), step.step(), location, step.surfacedAtStep());
      case ProblemContext.ExecuteCalculation.Preflight calculation ->
          new ProblemContext.ExecuteCalculation.Preflight(calculation.request(), location);
      case ProblemContext.ExecuteCalculation.Execution calculation ->
          new ProblemContext.ExecuteCalculation.Execution(calculation.request(), location);
      default -> context;
    };
  }

  private static dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation
      jsonLocationFor(PayloadException exception) {
    return switch (exception.jsonLocation()) {
      case PayloadLocation.PathOnly pathOnly ->
          dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation.pathOnly(
              pathOnly.jsonPathValue());
      case PayloadLocation.LineColumn lineColumn ->
          dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation.lineColumn(
              lineColumn.jsonLineValue(), lineColumn.jsonColumnValue());
      case PayloadLocation.Located located ->
          dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation.located(
              located.jsonPathValue(), located.jsonLineValue(), located.jsonColumnValue());
      case PayloadLocation.Unavailable _ ->
          dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation.unavailable();
    };
  }
}
