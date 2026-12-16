package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.cli.io.CliExecutionBindingsFactory;
import dev.erst.gridgrind.cli.render.PathGuidance;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.engine.api.GridGrindAdmission;
import dev.erst.gridgrind.engine.api.GridGrindEngine;
import dev.erst.gridgrind.engine.api.GridGrindRequestDoctor;
import dev.erst.gridgrind.engine.runtime.RequestPathReview;
import java.io.IOException;
import java.io.InputStream;
import java.io.UncheckedIOException;
import java.nio.file.Path;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.stream.Stream;

/** Builds machine-readable doctor reports from raw request payloads before execution begins. */
final class CliDoctorRequestAnalyzer {
  private final GridGrindRequestDoctor requestDoctor;

  CliDoctorRequestAnalyzer(GridGrindRequestDoctor requestDoctor) {
    this.requestDoctor = GridGrindRequestDoctor.requireNonNull(requestDoctor);
  }

  RequestDoctorReport diagnose(
      Optional<Path> requestPath,
      Optional<Path> executionRootPath,
      Optional<Path> tempRootPath,
      RequestIntake analysis,
      InputStream stdin)
      throws IOException {
    return diagnose(
        requestPath,
        executionRootPath,
        tempRootPath,
        Optional.empty(),
        Optional.empty(),
        analysis,
        stdin);
  }

  RequestDoctorReport diagnose(
      Optional<Path> requestPath,
      Optional<Path> executionRootPath,
      Optional<Path> tempRootPath,
      Optional<Path> grantPath,
      Optional<Path> secretsProviderPath,
      RequestIntake analysis,
      InputStream stdin)
      throws IOException {
    Objects.requireNonNull(requestPath, "requestPath must not be null");
    Objects.requireNonNull(executionRootPath, "executionRootPath must not be null");
    Objects.requireNonNull(tempRootPath, "tempRootPath must not be null");
    Objects.requireNonNull(grantPath, "grantPath must not be null");
    Objects.requireNonNull(secretsProviderPath, "secretsProviderPath must not be null");
    Objects.requireNonNull(analysis, "analysis must not be null");
    Objects.requireNonNull(stdin, "stdin must not be null");

    var decision =
        GridGrindEngine.admit(analysis, CliRequestReadFailureSupport.requestInput(requestPath));
    var staticReport = decision.report();
    if (CliPathArguments.isStandardInputPath(requestPath)
        && staticReport
            .summary()
            .map(RequestDoctorReport.Summary::requiresStandardInputBinding)
            .orElse(false)) {
      return standardInputConflict(analysis.requireCompletePlan(), staticReport);
    }
    if (!(decision instanceof GridGrindAdmission.Admitted admitted)
        || requestPath.or(() -> executionRootPath).isEmpty()) {
      return staticReport;
    }

    WorkbookPlan request = admitted.plan();
    var review =
        RequestPathReview.forPlan(
            request,
            CliExecutionBindingsFactory.executionWorkingDirectory(requestPath, executionRootPath));
    if (!review.problems().isEmpty()) {
      return RequestDoctorReport.invalid(
          staticReport.summary(), staticReport.warnings(), review.problems());
    }
    if (grantPath.isEmpty()) return staticReport;

    CliExecutionBindingsFactory.ManagedRequestInputs bindings;
    try {
      bindings =
          CliExecutionBindingsFactory.create(
              requestPath,
              executionRootPath,
              tempRootPath,
              grantPath,
              secretsProviderPath,
              admitted.requiresStandardInput(),
              stdin);
    } catch (CliExecutionBindingsFactory.StandardInputAlreadyAssigned conflict) {
      return standardInputConflict(request, staticReport);
    } catch (UncheckedIOException failure) {
      return executionFailure(staticReport, request, failure);
    }
    RequestDoctorReport report = null;
    try (bindings) {
      report = requestDoctor.diagnose(admitted, bindings.inputs());
    } catch (Exception exception) {
      if (report == null) throw exception;
      return executionFailure(report, request, exception);
    }
    return report;
  }

  private static RequestDoctorReport executionFailure(
      RequestDoctorReport report, WorkbookPlan request, Exception failure) {
    var problem =
        dev.erst.gridgrind.engine.api.GridGrindProblems.fromException(
            failure,
            new dev.erst.gridgrind.core.problem.ProblemContext.ExecuteRequest(
                requestShape(request)));
    return RequestDoctorReport.invalid(
        report.summary(),
        report.warnings(),
        Stream.concat(report.problems().stream(), Stream.of(problem)).toList());
  }

  private static RequestDoctorReport standardInputConflict(
      WorkbookPlan plan, RequestDoctorReport report) {
    var problem =
        dev.erst.gridgrind.engine.api.GridGrindProblems.problem(
            dev.erst.gridgrind.core.problem.GridGrindProblemCode.INVALID_REQUEST,
            PathGuidance.standardInputRequiresRequestMessage(),
            new dev.erst.gridgrind.core.problem.ProblemContext.ValidateRequest(requestShape(plan)),
            List.of());
    return RequestDoctorReport.invalid(
        report.summary(),
        report.warnings(),
        Stream.concat(Stream.of(problem), report.problems().stream()).toList());
  }

  private static ProblemContextRequestSurfaces.RequestShape requestShape(WorkbookPlan request) {
    return ProblemContextRequestSurfaces.RequestShape.forPlan(request);
  }
}
