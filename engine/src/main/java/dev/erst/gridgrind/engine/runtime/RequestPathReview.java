package dev.erst.gridgrind.engine.runtime;

import dev.erst.gridgrind.core.grant.GrantRequirements;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.GridGrindProblemDetail.Problem;
import dev.erst.gridgrind.core.problem.ProblemContext;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.RequestShape;
import dev.erst.gridgrind.engine.api.GridGrindProblems;
import java.io.IOException;
import java.nio.file.InvalidPathException;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Objects;

/** Qualifies a request's declared authority paths without opening file contents. */
public record RequestPathReview(
    GrantRequirements requirements, Map<String, Path> resolvedPaths, List<Problem> problems) {
  public RequestPathReview {
    resolvedPaths = Collections.unmodifiableMap(new LinkedHashMap<>(resolvedPaths));
    problems = List.copyOf(problems);
  }

  /** Returns a qualified path from a successful review. */
  public Path resolvedPath(String authoredPath) {
    return Objects.requireNonNull(resolvedPaths.get(authoredPath), "path was not qualified");
  }

  /** Uses the same path identity and containment checks as workbook execution. */
  public static RequestPathReview forPlan(WorkbookPlan request, Path root) {
    var identity = new RequestPathIdentity(root);
    var paths = new LinkedHashMap<String, Path>();
    var problems = new ArrayList<Problem>();
    var context = new ProblemContext.ValidateRequest(RequestShape.forPlan(request));
    GrantRequirements requirements =
        GrantRequirements.forRequest(
            request,
            declaration -> {
              try {
                paths.put(declaration.path(), identity.resolve(declaration.path()));
              } catch (IOException | InvalidPathException | RequestPathEscapeException failure) {
                problems.add(
                    GridGrindProblems.fromException(
                        failure, context.withJson(JsonLocation.pathOnly(declaration.field()))));
              }
            });
    return new RequestPathReview(requirements, paths, problems);
  }
}
