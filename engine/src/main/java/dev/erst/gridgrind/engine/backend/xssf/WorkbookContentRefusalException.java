package dev.erst.gridgrind.engine.backend.xssf;

import dev.erst.gridgrind.core.problem.WorkbookContentIssue;
import dev.erst.gridgrind.core.problem.WorkbookContentLocation;
import java.util.Objects;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** A known content refusal identified by the native reader or preservation operation. */
@SuppressWarnings("PMD.NonSerializableClass") // Native content diagnostics are process-local.
public final class WorkbookContentRefusalException extends RuntimeException {
  private static final long serialVersionUID = 1L;
  private final WorkbookContentIssue issue;
  private final Optional<WorkbookContentLocation> location;

  /** Retains the native cause privately while exposing only the core's safe refusal wording. */
  public WorkbookContentRefusalException(
      WorkbookContentIssue issue,
      Optional<WorkbookContentLocation> location,
      @Nullable Throwable cause) {
    this(issue, location, cause, Objects.requireNonNull(issue, "issue must not be null").message());
  }

  private WorkbookContentRefusalException(
      WorkbookContentIssue issue,
      Optional<WorkbookContentLocation> location,
      @Nullable Throwable cause,
      String message) {
    super(message, cause);
    this.issue = issue;
    this.location = Objects.requireNonNull(location, "location must not be null");
  }

  /** Describes a refused worksheet field discovered during a streamed summary step. */
  public static WorkbookContentRefusalException scannedField(
      WorkbookContentIssue issue, String partName, String field, @Nullable Throwable cause) {
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.of(partName),
                Optional.of(field),
                Optional.empty(),
                Optional.empty())),
        cause,
        fieldMessage(issue.message(), partName, field));
  }

  /** Describes the stored location when the problem context has no workbook content field. */
  public String messageWithPartField() {
    String message = Objects.requireNonNull(getMessage());
    return location
        .flatMap(value ->
            value
                .partName()
                .flatMap(
                    part -> value.fieldName().map(field -> fieldMessage(message, part, field))))
        .orElse(message);
  }

  private static String fieldMessage(String message, String part, String field) {
    return message + " Part " + part + ", field " + field + ".";
  }

  /** Identifies an external workbook whose part and field caused the refusal. */
  public WorkbookContentRefusalException(
      String workbookName, WorkbookContentRefusalException cause) {
    this(
        cause.issue,
        cause.location,
        cause,
        "Referenced workbook " + workbookName + ". " + cause.issue.message());
  }

  /** Returns the core-owned refusal reason and kind. */
  public WorkbookContentIssue issue() {
    return issue;
  }

  /** Returns only source coordinates established by the native operation. */
  public Optional<WorkbookContentLocation> location() {
    return location;
  }
}
