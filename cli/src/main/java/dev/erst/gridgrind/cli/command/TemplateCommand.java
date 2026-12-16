package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.cli.io.CliRequestReader;
import dev.erst.gridgrind.cli.io.CliResponseWriter;
import dev.erst.gridgrind.core.catalog.GridGrindProtocolCatalog;
import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.InvalidEncodingException;
import dev.erst.gridgrind.core.problem.InvalidJsonException;
import dev.erst.gridgrind.core.problem.InvalidRequestException;
import dev.erst.gridgrind.core.problem.InvalidRequestShapeException;
import dev.erst.gridgrind.engine.api.GridGrindEngine;
import dev.erst.gridgrind.engine.runtime.RequestPathReview;
import dev.erst.gridgrind.json.codec.GridGrindJson;
import dev.erst.gridgrind.json.codec.GridGrindJsonOutput;
import dev.erst.gridgrind.json.codec.RequestDiagnosticRedactor;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.file.Path;
import java.util.Optional;

/** Owns the template command output. */
final class TemplateCommand {
  private TemplateCommand() {}

  static int request(
      CliCommand.TemplateRequest command,
      boolean prettyJson,
      OutputStream stdout,
      OutputStream stderr,
      CliResponseWriter responseWriter)
      throws IOException {
    return responseWriter.writePayload(
        command.responsePath(),
        stdout,
        stderr,
        GridGrindJsonOutput.writeRequestBytes(
            GridGrindProtocolCatalog.requestTemplate(), prettyJson),
        0);
  }

  static int grant(
      CliCommand.TemplateGrant command,
      boolean prettyJson,
      OutputStream stdout,
      OutputStream stderr,
      CliResponseWriter responseWriter)
      throws IOException {
    if (command.forRequestPath().isEmpty()) {
      return responseWriter.writePayload(
          command.responsePath(),
          stdout,
          stderr,
          GridGrindJsonOutput.writeGrantBytes(ExecutionGrant.denied(), prettyJson),
          0);
    }
    Path requestPath = command.forRequestPath().orElseThrow().toAbsolutePath().normalize();
    WorkbookPlan plan;
    try {
      var requestInput = Optional.of(requestPath);
      var intake =
          GridGrindJson.analyzeRequest(
              new CliRequestReader().readBytes(requestInput, InputStream.nullInputStream()));
      CliExecutionArgumentValidation.validatePlanPaths(
          command.responsePath(),
          requestInput,
          Optional.empty(),
          Optional.empty(),
          intake.boundFragments());
      plan = GridGrindJson.requireValidRequest(intake);
    } catch (IOException
        | InvalidEncodingException
        | InvalidJsonException
        | InvalidRequestShapeException
        | InvalidRequestException failure) {
      return CliRequestReadFailureSupport.write(
          responseWriter,
          "template grant",
          command.forRequestPath(),
          command.responsePath(),
          stdout,
          stderr,
          failure,
          Optional.of(RequestDiagnosticRedactor.forRequestType(WorkbookPlan.class)),
          prettyJson);
    }
    var admission = GridGrindEngine.admit(plan);
    if (!admission.report().valid()) {
      return responseWriter.writeCommandError(
          command.responsePath(),
          stdout,
          stderr,
          CommandErrors.readRequestFailures("template grant", admission.report().problems()),
          prettyJson);
    }
    var review =
        RequestPathReview.forPlan(plan, java.util.Objects.requireNonNull(requestPath.getParent()));
    if (!review.problems().isEmpty()) {
      return responseWriter.writeCommandError(
          Optional.empty(),
          stdout,
          stderr,
          CommandErrors.readRequestFailures("template grant", review.problems()),
          prettyJson);
    }
    ExecutionGrant template = CliGrantDrafts.derive(review);
    return responseWriter.writePayload(
        command.responsePath(),
        stdout,
        stderr,
        GridGrindJsonOutput.writeGrantBytes(template, prettyJson),
        0);
  }
}
