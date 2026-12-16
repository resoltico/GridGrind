package dev.erst.gridgrind.json.codec;

import dev.erst.gridgrind.core.catalog.Catalog;
import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.problem.AuthorityDocumentIssue;
import dev.erst.gridgrind.core.problem.InvalidAuthorityException;
import dev.erst.gridgrind.core.problem.ProblemContextRequestSurfaces.JsonLocation;
import dev.erst.gridgrind.core.problem.RequestDoctorReport;
import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.json.intake.GridGrindRequestDecoder;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Path;
import java.util.Objects;

/** Shared JSON codec for the GridGrind protocol. */
public final class GridGrindJson {
  /** Whole authority-document limit, independent of request and input snapshot limits. */
  public static final int MAX_AUTHORITY_DOCUMENT_BYTES = 16 * 1024 * 1024;

  private GridGrindJson() {}

  /** Reads a request from an input stream without closing the caller-owned stream. */
  public static WorkbookPlan readRequest(InputStream inputStream) throws IOException {
    Objects.requireNonNull(inputStream, "inputStream must not be null");
    byte[] bytes = readRequestBytes(inputStream);
    return readRequest(bytes);
  }

  /** Reads a request from a byte array. */
  public static WorkbookPlan readRequest(byte[] bytes) throws IOException {
    return requireValidRequest(analyzeRequest(bytes));
  }

  /** Reads a request from one in-memory JSON string without exposing a checked I/O seam. */
  public static WorkbookPlan readRequest(String json) {
    Objects.requireNonNull(json, "json must not be null");
    return requireValidRequest(analyzeRequest(json.getBytes(StandardCharsets.UTF_8)));
  }

  /** Completes strict reading of an analyzed request, refusing its first structural problem. */
  public static WorkbookPlan requireValidRequest(RequestIntake intake) {
    Objects.requireNonNull(intake, "intake must not be null");
    intake.structuralProblems().stream()
        .findFirst()
        .ifPresent(problem -> {
          throw problem.exception();
        });
    return intake.requireCompletePlan();
  }

  /** Analyses one request byte stream without discarding valid sibling fragments after a defect. */
  public static RequestIntake analyzeRequest(InputStream inputStream) throws IOException {
    Objects.requireNonNull(inputStream, "inputStream must not be null");
    return analyzeRequest(readRequestBytes(inputStream));
  }

  /** Reads at most the request limit plus one overflow byte, borrowing the supplied stream. */
  public static byte[] readRequestBytes(InputStream inputStream) throws IOException {
    Objects.requireNonNull(inputStream, "inputStream must not be null");
    return readWithLookahead(
        inputStream,
        Math.toIntExact(maxRequestDocumentBytes()),
        () -> GridGrindJsonMapperSupport.requestTooLarge(null));
  }

  // Some host streams can return zero from a positive bulk read. Ensure forward progress.
  private static byte[] readWithLookahead(
      InputStream stream,
      int limit,
      java.util.function.Supplier<? extends RuntimeException> overflow)
      throws IOException {
    var bytes = new java.io.ByteArrayOutputStream();
    byte[] buffer = new byte[8192];
    int remaining = limit;
    while (remaining > 0) {
      int count = stream.read(buffer, 0, Math.min(buffer.length, remaining));
      if (count < 0) return bytes.toByteArray();
      if (count == 0) {
        int next = stream.read();
        if (next < 0) return bytes.toByteArray();
        bytes.write(next);
        remaining--;
      } else {
        bytes.write(buffer, 0, count);
        remaining -= count;
      }
    }
    if (stream.read() >= 0) throw overflow.get();
    return bytes.toByteArray();
  }

  /** Analyses one UTF-8 request document into bound fragments and every structural problem. */
  public static RequestIntake analyzeRequest(byte[] bytes) {
    Objects.requireNonNull(bytes, "bytes must not be null");
    return GridGrindRequestDecoder.analyze(bytes);
  }

  /** Reads one explicit authority document using the supplied root for its relative paths. */
  public static ExecutionGrant readGrant(byte[] bytes, Path root) throws IOException {
    Objects.requireNonNull(bytes, "bytes must not be null");
    Objects.requireNonNull(root, "root must not be null");
    if (bytes.length > MAX_AUTHORITY_DOCUMENT_BYTES) throw authorityDocumentTooLarge();
    var mapper = GridGrindJsonMapperSupport.GRANT_JSON_MAPPER;
    try (var parser = mapper.createParser(bytes)) {
      return readAuthorityValue(parser, mapper, root);

    } catch (InvalidAuthorityException known) {
      throw known;
    } catch (UnexpectedAuthorityReadException unexpected) {
      throw unexpected;
    } catch (RuntimeException unexpected) {
      throw new UnexpectedAuthorityReadException(unexpected);
    }
  }

  /** Reads bounded authority bytes without closing the caller-owned input. */
  public static ExecutionGrant readGrant(InputStream stream, Path root) throws IOException {
    Objects.requireNonNull(stream, "stream must not be null");
    Objects.requireNonNull(root, "root must not be null");
    return readGrant(
        readWithLookahead(
            stream, MAX_AUTHORITY_DOCUMENT_BYTES, GridGrindJson::authorityDocumentTooLarge),
        root);
  }

  private static InvalidAuthorityException authorityDocumentTooLarge() {
    return new InvalidAuthorityException(
        AuthorityDocumentIssue.DOCUMENT_TOO_LARGE,
        JsonLocation.byteOffset(MAX_AUTHORITY_DOCUMENT_BYTES),
        null);
  }

  private static ExecutionGrant readAuthorityValue(
      tools.jackson.core.JsonParser parser,
      tools.jackson.databind.json.JsonMapper mapper,
      Path root) {
    tools.jackson.core.JsonToken token;
    try {
      token = parser.nextToken();
    } catch (RuntimeException failure) {
      throw AuthorityReadFailures.translate(failure, parser);
    }
    if (token == null || token == tools.jackson.core.JsonToken.VALUE_NULL) {
      throw AuthorityReadFailures.rootRefusal(parser);
    }
    try {
      return Objects.requireNonNull(
          mapper
              .readerFor(ExecutionGrant.class)
              .withAttribute(
                  GrantPathDeserializer.ROOT_ATTRIBUTE, root.toAbsolutePath().normalize())
              .readValue(parser),
          "Authority reader must not return null");
    } catch (RuntimeException failure) {
      throw AuthorityReadFailures.translate(failure, parser);
    }
  }

  /** Reads a response from an input stream without closing the caller-owned stream. */
  public static WorkbookResult readWorkbookResult(InputStream inputStream) throws IOException {
    Objects.requireNonNull(inputStream, "inputStream must not be null");
    return GridGrindJsonCodecSupport.readValue(
        inputStream,
        GridGrindJsonMapperSupport.JSON_MAPPER,
        WorkbookResult.class,
        JsonReadFailures::syntax);
  }

  /** Reads a response from a byte array. */
  public static WorkbookResult readWorkbookResult(byte[] bytes) throws IOException {
    Objects.requireNonNull(bytes, "bytes must not be null");
    return GridGrindJsonCodecSupport.readValue(
        bytes,
        GridGrindJsonMapperSupport.JSON_MAPPER,
        WorkbookResult.class,
        JsonReadFailures::syntax);
  }

  /** Reads a protocol catalog from an input stream without closing the caller-owned stream. */
  public static Catalog readProtocolCatalog(InputStream inputStream) throws IOException {
    Objects.requireNonNull(inputStream, "inputStream must not be null");
    return GridGrindJsonCodecSupport.readValue(
        inputStream,
        GridGrindJsonMapperSupport.JSON_MAPPER,
        Catalog.class,
        JsonReadFailures::syntax);
  }

  /** Reads a protocol catalog from a byte array. */
  public static Catalog readProtocolCatalog(byte[] bytes) throws IOException {
    Objects.requireNonNull(bytes, "bytes must not be null");
    return GridGrindJsonCodecSupport.readValue(
        bytes, GridGrindJsonMapperSupport.JSON_MAPPER, Catalog.class, JsonReadFailures::syntax);
  }

  /** Reads a request doctor report from an input stream without closing the caller-owned stream. */
  public static RequestDoctorReport readRequestDoctorReport(InputStream inputStream)
      throws IOException {
    Objects.requireNonNull(inputStream, "inputStream must not be null");
    return GridGrindJsonCodecSupport.readValue(
        inputStream,
        GridGrindJsonMapperSupport.JSON_MAPPER,
        RequestDoctorReport.class,
        JsonReadFailures::syntax);
  }

  /** Reads a request doctor report from a byte array. */
  public static RequestDoctorReport readRequestDoctorReport(byte[] bytes) throws IOException {
    Objects.requireNonNull(bytes, "bytes must not be null");
    return GridGrindJsonCodecSupport.readValue(
        bytes,
        GridGrindJsonMapperSupport.JSON_MAPPER,
        RequestDoctorReport.class,
        JsonReadFailures::syntax);
  }

  /** Returns the maximum accepted JSON request document length in bytes. */
  public static long maxRequestDocumentBytes() {
    return GridGrindJsonMapperSupport.maxRequestDocumentBytes();
  }

  /** Rejects one request payload length that exceeds the documented transport limit. */
  public static void requireSupportedRequestLength(long lengthBytes) {
    GridGrindJsonMapperSupport.requireSupportedRequestLength(lengthBytes);
  }
}
