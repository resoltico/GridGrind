package dev.erst.gridgrind.json.schema;

import dev.erst.gridgrind.core.grant.ExecutionGrant;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.result.WorkbookResult;
import dev.erst.gridgrind.json.codec.GridGrindJsonMapperSupport;
import java.util.EnumMap;
import java.util.Locale;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import tools.jackson.databind.cfg.JsonNodeFeature;
import tools.jackson.databind.json.JsonMapper;
import tools.jackson.databind.node.ObjectNode;

/** Publishes deterministic Draft 2020-12 schemas from the canonical document models. */
public final class JsonSchemas {
  private static final JsonMapper JSON =
      JsonMapper.builder().enable(JsonNodeFeature.WRITE_PROPERTIES_SORTED).build();
  private static final ObjectNode GRANT_SCHEMA =
      SchemaGenerator.generate(ExecutionGrant.class, false);
  private static final Map<Document, String> DOCUMENTS = documents();

  private JsonSchemas() {}

  /** The three externally exchanged document contracts. */
  public enum Document {
    REQUEST(WorkbookPlan.class),
    GRANT(ExecutionGrant.class),
    RESPONSE(WorkbookResult.class);

    private final Class<?> rootType;

    Document(Class<?> rootType) {
      this.rootType = rootType;
    }

    /** Returns the canonical model that owns this document. */
    public Class<?> rootType() {
      return rootType;
    }

    /** Returns the generated schema artifact name. */
    public String fileName() {
      return name().toLowerCase(Locale.ROOT) + ".schema.json";
    }
  }

  /** Returns an immutable JSON schema document; callers cannot mutate shared schema state. */
  public static String document(Document document) {
    return Objects.requireNonNull(DOCUMENTS.get(document));
  }

  /** Describes the grant schema at a parser location without using the authored value. */
  public static String expectedGrantShape(Optional<String> path) {
    return new GrantSchemaShape(GRANT_SCHEMA).describe(path);
  }

  @SuppressWarnings(
      "PMD.UseConcurrentHashMap") // Constructed locally, then published as an immutable map.
  private static Map<Document, String> documents() {
    Map<Document, String> documents = new EnumMap<>(Document.class);
    for (Document document : Document.values()) {
      var schema =
          document == Document.GRANT
              ? GRANT_SCHEMA
              : SchemaGenerator.generate(document.rootType(), document == Document.RESPONSE);
      documents.put(
          document,
          GridGrindJsonMapperSupport.referenceWriter(JSON).writeValueAsString(schema) + "\n");
    }
    return Map.copyOf(documents);
  }
}
