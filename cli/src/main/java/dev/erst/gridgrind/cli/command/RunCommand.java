package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.cli.io.CliAuthorityDocumentException;
import dev.erst.gridgrind.cli.io.CliAuthorityIOException;
import dev.erst.gridgrind.cli.io.CliAuthorityUnexpectedException;
import dev.erst.gridgrind.cli.io.CliExecutionBindingsFactory.StandardInputAlreadyAssigned;
import dev.erst.gridgrind.cli.io.CliProgressJsonlSink;
import dev.erst.gridgrind.cli.io.CliRequestReader;
import dev.erst.gridgrind.cli.io.CliResponseReservation;
import dev.erst.gridgrind.cli.io.CliResponseWriter;
import dev.erst.gridgrind.cli.render.PathGuidance;
import dev.erst.gridgrind.core.problem.InvalidEncodingException;
import dev.erst.gridgrind.core.problem.InvalidJsonException;
import dev.erst.gridgrind.core.problem.InvalidRequestException;
import dev.erst.gridgrind.core.problem.InvalidRequestShapeException;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.core.result.CommandError;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.engine.api.GridGrindAdmission;
import dev.erst.gridgrind.engine.api.GridGrindEngine;
import dev.erst.gridgrind.engine.api.GridGrindRequestExecutor;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import dev.erst.gridgrind.json.codec.RequestDiagnosticRedactor;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.UncheckedIOException;
import java.util.Objects;
import java.util.Optional;

/** Executing and request-doctor CLI flows. */
final class RunCommand {
  private final GridGrindRequestExecutor requestExecutor;
  private final CliRequestReader requestReader;
  private final CliResponseWriter responseWriter;

  RunCommand(
      GridGrindRequestExecutor requestExecutor,
      CliRequestReader requestReader,
      CliResponseWriter responseWriter) {
    this.requestExecutor = GridGrindRequestExecutor.requireNonNull(requestExecutor);
    this.requestReader = Objects.requireNonNull(requestReader, "requestReader must not be null");
    this.responseWriter = Objects.requireNonNull(responseWriter, "responseWriter must not be null");
  }

  int executeCommand(
      CliCommand.Run command,
      InputStream stdin,
      OutputStream stdout,
      OutputStream stderr,
      boolean prettyJson)
      throws IOException {
    if (CliPathArguments.isStandardInputPath(command.requestPath())
        && command.executionRootPath().isEmpty()) {
      return responseWriter.writeCommandError(
          command.responsePath(), stdout, stderr, stdinExecutionRootFailure("run"), prettyJson);
    }

    RequestIntake analysis;
    Optional<RequestDiagnosticRedactor> requestRedactor = Optional.empty();
    try {
      byte[] requestBytes = requestReader.readBytes(command.requestPath(), stdin);
      analysis = GridGrindJson.analyzeRequest(requestBytes);
      requestRedactor =
          Optional.of(
              RequestDiagnosticRedactor.forRequestType(
                  dev.erst.gridgrind.core.plan.WorkbookPlan.class));
    } catch (InvalidEncodingException
        | InvalidJsonException
        | InvalidRequestShapeException
        | InvalidRequestException exception) {
      return CliRequestReadFailureSupport.write(
          responseWriter,
          "run",
          command.requestPath(),
          command.responsePath(),
          stdout,
          stderr,
          exception,
          requestRedactor,
          prettyJson);
    } catch (IOException exception) {
      return CliRequestReadFailureSupport.write(
          responseWriter,
          "run",
          command.requestPath(),
          command.responsePath(),
          stdout,
          stderr,
          exception,
          requestRedactor,
          prettyJson);
    }

    CliExecutionArgumentValidation.validatePlanPaths(
        command.responsePath(),
        command.requestPath(),
        command.executionRootPath(),
        command.secretsProviderPath(),
        analysis.boundFragments());
    RequestDiagnosticRedactor redactor = requestRedactor.orElseThrow();
    var decision =
        GridGrindEngine.admit(
            analysis, CliRequestReadFailureSupport.requestInput(command.requestPath()));
    if (CliPathArguments.isStandardInputPath(command.requestPath())
        && decision
            .report()
            .summary()
            .map(RequestDoctorReport.Summary::requiresStandardInputBinding)
            .orElse(false)) {
      return responseWriter.writeCommandError(
          command.responsePath(), stdout, stderr, stdinPayloadConflict(), redactor, prettyJson);
    }
    if (!(decision instanceof GridGrindAdmission.Admitted admitted)) {
      return responseWriter.writeCommandError(
          command.responsePath(),
          stdout,
          stderr,
          CommandErrors.readRequestFailures("run", decision.report().problems()),
          redactor,
          prettyJson);
    }

    if (command.secretsProviderPath().isPresent()
        && java.nio.file.Files.exists(
            command.secretsProviderPath().orElseThrow(), java.nio.file.LinkOption.NOFOLLOW_LINKS)
        && !java.nio.file.Files.isDirectory(
            command.secretsProviderPath().orElseThrow(), java.nio.file.LinkOption.NOFOLLOW_LINKS)) {
      return responseWriter.writeCommandError(
          command.responsePath(),
          stdout,
          stderr,
          CommandErrors.invalidArguments(
              "run",
              Optional.of("--secrets-provider"),
              "--secrets-provider must name a directory",
              ArgumentFailure.DIRECTORY_REQUIRED),
          redactor,
          prettyJson);
    }

    Optional<CliResponseReservation> reservation;
    try {
      reservation =
          command.responsePath().isPresent()
              ? Optional.of(CliResponseReservation.reserve(command.responsePath().orElseThrow()))
              : Optional.empty();
    } catch (CliResponseReservation.ResponseReservationException exception) {
      return responseWriter.writeCommandError(
          Optional.empty(), stdout, stderr, reservationFailure(exception), prettyJson);
    }

    try (var reserved = reservation.orElse(null)) {
      WorkbookResult result;
      try {
        result =
            CliExecutionFailureSupport.executeStarted(
                requestExecutor,
                admitted,
                new CliExecutionFailureSupport.ExecutionInputs(
                    command.requestPath(),
                    command.executionRootPath(),
                    command.tempRootPath(),
                    command.grantPath(),
                    command.secretsProviderPath(),
                    stdin,
                    new CliProgressJsonlSink(stderr)));
      } catch (StandardInputAlreadyAssigned conflict) {
        return writeError(reservation, stdout, stderr, stdinPayloadConflict(), prettyJson);
      } catch (CliAuthorityDocumentException refusal) {
        return writeError(
            reservation,
            stdout,
            stderr,
            CliAuthorityFailureSupport.commandError(
                "run", refusal.authorityPath(), refusal.refusal()),
            prettyJson);
      } catch (CliAuthorityIOException failure) {
        return writeError(
            reservation,
            stdout,
            stderr,
            CliAuthorityFailureSupport.commandError("run", failure.authorityPath(), failure),
            prettyJson);
      } catch (CliAuthorityUnexpectedException failure) {
        return writeError(
            reservation,
            stdout,
            stderr,
            CliAuthorityFailureSupport.commandError("run", failure.authorityPath(), failure),
            prettyJson);
      } catch (Error failureCause) {
        WorkbookResult failure =
            CliExecutionFailureSupport.failureBeforeExecution(admitted.plan(), failureCause);
        int exit = CliExitCodes.forWorkbookResult(failure);
        return reserved == null
            ? responseWriter.write(
                Optional.empty(), stdout, stderr, failure, exit, redactor, prettyJson)
            : responseWriter.writeReserved(
                reserved, stdout, stderr, failure, exit, redactor, prettyJson);
      } catch (IOException | UncheckedIOException exception) {
        result = CliExecutionFailureSupport.failureBeforeExecution(admitted.plan(), exception);
      }
      if (result instanceof WorkbookResult.Failure failure
          && failure.problem().code()
              == dev.erst.gridgrind.core.problem.GridGrindProblemCode.HEAP_EXHAUSTED) {
        int exit = CliExitCodes.forWorkbookResult(failure);
        return reserved == null
            ? responseWriter.write(
                Optional.empty(), stdout, stderr, failure, exit, redactor, prettyJson)
            : responseWriter.writeReserved(
                reserved, stdout, stderr, failure, exit, redactor, prettyJson);
      }
      result = CliResponseWriter.withTransportWarnings(result, analysis);
      int exit = CliExitCodes.forWorkbookResult(result);
      return reserved == null
          ? responseWriter.write(
              Optional.empty(), stdout, stderr, result, exit, redactor, prettyJson)
          : responseWriter.writeReserved(
              reserved, stdout, stderr, result, exit, redactor, prettyJson);
    }
  }

  private static CommandError stdinPayloadConflict() {
    return CommandErrors.invalidArguments(
        "run",
        Optional.of("--request"),
        PathGuidance.standardInputRequiresRequestMessage(),
        ArgumentFailure.CONFLICTING_STDIN);
  }

  private int writeError(
      Optional<CliResponseReservation> reservation,
      OutputStream stdout,
      OutputStream stderr,
      CommandError error,
      boolean prettyJson)
      throws IOException {
    return reservation.isPresent()
        ? responseWriter.writeReservedCommandError(
            reservation.orElseThrow(), stdout, stderr, error, prettyJson)
        : responseWriter.writeCommandError(Optional.empty(), stdout, stderr, error, prettyJson);
  }

  private static CommandError reservationFailure(
      CliResponseReservation.ResponseReservationException exception) {
    ArgumentFailure failure =
        switch (exception.reason()) {
          case EXISTS -> ArgumentFailure.RESPONSE_EXISTS;
          case DIRECTORY -> ArgumentFailure.RESPONSE_DIRECTORY;
          case UNWRITABLE -> ArgumentFailure.RESPONSE_UNWRITABLE;
        };
    return CommandErrors.invalidArguments(
        "run", Optional.of("--response"), Objects.requireNonNull(exception.getMessage()), failure);
  }

  private static dev.erst.gridgrind.core.result.CommandError stdinExecutionRootFailure(
      String command) {
    return CommandErrors.invalidArguments(
        command,
        Optional.of("--execution-root"),
        PathGuidance.stdinExecutionRootRequiredMessage(),
        ArgumentFailure.MISSING_STDIN_ROOT);
  }
}
