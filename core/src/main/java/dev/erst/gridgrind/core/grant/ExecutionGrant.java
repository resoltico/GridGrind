package dev.erst.gridgrind.core.grant;

import dev.erst.gridgrind.core.metadata.Union;
import dev.erst.gridgrind.core.metadata.Variant;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.source.SecretReference;
import java.nio.file.Path;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;

/** Explicit authority for one execution; workbook plans cannot create this grant. */
@dev.erst.gridgrind.core.limits.EnforcesLimit({
  dev.erst.gridgrind.core.limits.Limit.ID_INPUT_SNAPSHOT_BYTES
})
public record ExecutionGrant(
    @dev.erst.gridgrind.core.metadata.FieldRule(
            kind = dev.erst.gridgrind.core.metadata.FieldRule.Kind.NUMBER_RANGE,
            minimum = 0,
            maximum = Long.MAX_VALUE)
        long maxInputSnapshotBytes,
    List<ReadAuthority> readableResources,
    List<String> operationIds,
    WorkbookTargetAuthority targetAuthority,
    PublicationAuthority publicationAuthority,
    List<SecretReference> allowedSecretReferences,
    AcceptancePolicy acceptancePolicy) {
  public ExecutionGrant {
    if (maxInputSnapshotBytes < 0) {
      throw invalid("maxInputSnapshotBytes", "maxInputSnapshotBytes must be nonnegative");
    }
    readableResources = copyReadableResources(readableResources);
    operationIds = copyOperationIds(operationIds);
    Objects.requireNonNull(targetAuthority, "targetAuthority must not be null");
    Objects.requireNonNull(publicationAuthority, "publicationAuthority must not be null");
    allowedSecretReferences = copySecretReferences(allowedSecretReferences);
    Objects.requireNonNull(acceptancePolicy, "acceptancePolicy must not be null");
  }

  /** Checks cumulative external snapshot consumption without overflowing a signed long. */
  public void requireInputSnapshotBytes(
      long consumed, long additional, String source, long observedSourceBytes) {
    if (consumed < 0 || additional < 0) {
      throw new IllegalArgumentException("Input snapshot byte counts must be nonnegative");
    }
    Objects.requireNonNull(source, "source must not be null");
    if (observedSourceBytes < 0) {
      throw new IllegalArgumentException("Observed source size must not be negative");
    }
    if (consumed > maxInputSnapshotBytes || additional > maxInputSnapshotBytes - consumed) {
      throw new IllegalArgumentException(
          "Host input snapshot byte budget exceeded for "
              + source
              + ": observed source size at least "
              + observedSourceBytes
              + " bytes; budget "
              + maxInputSnapshotBytes
              + " bytes");
    }
  }

  private static List<ReadAuthority> copyReadableResources(List<ReadAuthority> readableResources) {
    Objects.requireNonNull(readableResources, "readableResources must not be null");
    Set<ReadAuthority> unique = new LinkedHashSet<>();
    for (ReadAuthority resource : readableResources) {
      unique.add(
          Objects.requireNonNull(resource, "readableResources must not contain null values"));
    }
    return List.copyOf(unique);
  }

  private static List<String> copyOperationIds(List<String> operationIds) {
    Objects.requireNonNull(operationIds, "operationIds must not be null");
    Set<String> unique = new LinkedHashSet<>();
    for (String operationId : operationIds) {
      String normalized =
          Objects.requireNonNull(operationId, "operationIds must not contain null values");
      if (!normalized.matches("[A-Z][A-Z0-9_]*")) {
        throw invalid("operationIds", "operationIds must contain SCREAMING_SNAKE_CASE values");
      }
      if (!dev.erst.gridgrind.core.catalog.GridGrindProtocolCatalog.isOperationId(normalized)) {
        throw invalid("operationIds", "unknown operationId: " + normalized);
      }
      unique.add(normalized);
    }
    return List.copyOf(unique);
  }

  private static List<SecretReference> copySecretReferences(
      List<SecretReference> allowedSecretReferences) {
    Objects.requireNonNull(allowedSecretReferences, "allowedSecretReferences must not be null");
    return List.copyOf(new LinkedHashSet<>(allowedSecretReferences));
  }

  /** Returns explicit authority permitting no operations, reads, secrets or publication. */
  public static ExecutionGrant denied() {
    return new ExecutionGrant(
        0,
        List.of(),
        List.of(),
        new WorkbookTargetAuthority.WorkbookWide(),
        new PublicationAuthority.None(),
        List.of(),
        AcceptancePolicy.minimum());
  }

  private static dev.erst.gridgrind.core.problem.ValueInvariantException invalid(
      String field, String message) {
    return new dev.erst.gridgrind.core.problem.ValueInvariantException(
        new dev.erst.gridgrind.core.problem.MessageInvariant(
            message, java.util.Optional.of(field)));
  }

  private static Optional<String> canonicalDigest(Optional<String> value, String field) {
    Objects.requireNonNull(value, field + " must not be null");
    value.ifPresent(digest -> {
      if (!digest.matches("[a-f0-9]{64}")) {
        throw invalid(field, "Expected a SHA-256 digest of 64 lowercase hexadecimal characters.");
      }
    });
    return value;
  }

  /** One resource the trusted host permits the execution to read. */
  @Union(discriminator = "type")
  public sealed interface ReadAuthority permits ReadAuthority.File, ReadAuthority.Stdin {
    /** Grants reading exactly one normalized file resource. */
    @Variant(id = "FILE", summary = "Grant reading one exact normalized file resource.")
    record File(
        Path path,
        @dev.erst.gridgrind.core.metadata.WireDefault(
                factory = Optional.class,
                method = "empty",
                omit = true)
            Optional<String> expectedSnapshotSha256)
        implements ReadAuthority {
      public File {
        path = Objects.requireNonNull(path, "path must not be null").toAbsolutePath().normalize();
        expectedSnapshotSha256 = canonicalDigest(expectedSnapshotSha256, "expectedSnapshotSha256");
      }

      /** Grants a path whose retained bytes may vary between runs. */
      public File(Path path) {
        this(path, Optional.empty());
      }
    }

    /** Grants consumption of the host-bound standard-input payload. */
    @Variant(
        id = "STANDARD_INPUT",
        summary = "Grant consumption of the bound standard-input payload.")
    record Stdin() implements ReadAuthority {}
  }

  /** Workbook scope the host permits operations to affect or inspect. */
  @Union(discriminator = "type")
  public sealed interface WorkbookTargetAuthority permits WorkbookTargetAuthority.WorkbookWide {
    /** Grants workbook-wide operation effects. */
    @Variant(id = "WORKBOOK_WIDE", summary = "Grant workbook-wide operations.")
    record WorkbookWide() implements WorkbookTargetAuthority {}
  }

  /** Publication authority for the final workbook artifact. */
  @Union(discriminator = "type")
  public sealed interface PublicationAuthority
      permits PublicationAuthority.None,
          PublicationAuthority.SaveAs,
          PublicationAuthority.OverwriteSource {
    /** Grants no final workbook publication. */
    @Variant(id = "NONE", summary = "Grant no workbook publication authority.")
    record None() implements PublicationAuthority {}

    /** Grants one exact SAVE_AS target and collision policy. */
    @Variant(
        id = "SAVE_AS",
        summary = "Grant publication to one exact output path and collision policy.")
    record SaveAs(
        Path path,
        WorkbookPlan.WorkbookPersistence.IfExists ifExists,
        @dev.erst.gridgrind.core.metadata.WireDefault(
                factory = Optional.class,
                method = "empty",
                omit = true)
            Optional<String> expectedDestinationSha256)
        implements PublicationAuthority {
      public SaveAs {
        path = Objects.requireNonNull(path, "path must not be null").toAbsolutePath().normalize();
        Objects.requireNonNull(ifExists, "ifExists must not be null");
        expectedDestinationSha256 =
            canonicalDigest(expectedDestinationSha256, "expectedDestinationSha256");
        if (ifExists == WorkbookPlan.WorkbookPersistence.IfExists.REJECT
            && expectedDestinationSha256.isPresent()) {
          throw invalid(
              "expectedDestinationSha256",
              "Create-only publication requires an absent destination.");
        }
      }

      /** Builds a publication draft without approving an existing destination version. */
      public SaveAs(Path path, WorkbookPlan.WorkbookPersistence.IfExists ifExists) {
        this(path, ifExists, Optional.empty());
      }
    }

    /** Grants overwriting exactly the admitted existing workbook source. */
    @Variant(
        id = "OVERWRITE_SOURCE",
        summary = "Grant replacement of the admitted existing workbook source.")
    record OverwriteSource(
        @dev.erst.gridgrind.core.metadata.WireDefault(
                factory = Optional.class,
                method = "empty",
                omit = true)
            Optional<String> expectedDestinationSha256)
        implements PublicationAuthority {
      public OverwriteSource {
        expectedDestinationSha256 =
            canonicalDigest(expectedDestinationSha256, "expectedDestinationSha256");
      }
    }
  }
}
