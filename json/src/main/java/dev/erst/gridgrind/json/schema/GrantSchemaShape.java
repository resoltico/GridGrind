package dev.erst.gridgrind.json.schema;

import java.util.List;
import java.util.Optional;
import java.util.regex.Pattern;
import tools.jackson.databind.JsonNode;

/** Projects the expected JSON shape at the safest known path in an authority refusal. */
final class GrantSchemaShape {
  private static final Pattern ARRAY_INDEX = Pattern.compile("\\[\\d+]");
  private final JsonNode schema;

  GrantSchemaShape(JsonNode schema) {
    this.schema = schema;
  }

  String describe(Optional<String> path) {
    List<JsonNode> choices = List.of(resolve(schema));
    if (path.isPresent()) {
      String[] parts = ARRAY_INDEX.matcher(path.orElseThrow()).replaceAll(".[]").split("\\.", -1);
      for (String part : parts) {
        List<JsonNode> members =
            choices.stream()
                .flatMap(choice -> variants(choice).stream())
                .map(choice ->
                    "[]".equals(part) ? choice.path("items") : choice.path("properties").path(part))
                .filter(JsonNode::isObject)
                .map(this::resolve)
                .distinct()
                .toList();
        if (members.isEmpty()) {
          break;
        }
        choices = members;
      }
    }
    return alternatives(choices.stream().map(this::describeNode).distinct().toList());
  }

  private JsonNode resolve(JsonNode node) {
    return node.has("$ref") ? schema.at(node.path("$ref").asString().substring(1)) : node;
  }

  private List<JsonNode> variants(JsonNode node) {
    return node.has("oneOf")
        ? node.path("oneOf").valueStream().map(this::resolve).toList()
        : List.of(node);
  }

  private String describeNode(JsonNode node) {
    if (node.has("oneOf")) {
      List<String> tags =
          variants(node).stream()
              .map(variant -> variant.path("properties").path("type").path("const"))
              .filter(JsonNode::isString)
              .map(JsonNode::asString)
              .toList();
      if (!tags.isEmpty() && tags.size() == node.path("oneOf").size()) {
        return "an object with type " + alternatives(tags);
      }
      return alternatives(variants(node).stream().map(this::describeNode).distinct().toList());
    }
    if (node.has("const")) {
      return "the value " + node.path("const").toString();
    }
    return switch (node.path("type").asString("")) {
      case "array" -> "an array of " + elementType(resolve(node.path("items")));
      case "object" -> describeObject(node);
      case "integer" -> "an integer";
      case "number" -> "a number";
      case "boolean" -> "a boolean";
      case "string" -> "a string";
      default -> "the shape declared in the grant schema";
    };
  }

  private String elementType(JsonNode node) {
    if (node.has("oneOf")) {
      return alternatives(variants(node).stream().map(this::elementType).distinct().toList());
    }
    return switch (node.path("type").asString("")) {
      case "array" -> "arrays";
      case "object" -> "objects";
      case "integer" -> "integers";
      case "number" -> "numbers";
      case "boolean" -> "booleans";
      case "string" -> "strings";
      default -> "values matching the grant schema";
    };
  }

  private static String describeObject(JsonNode node) {
    List<String> required = node.path("required").valueStream().map(JsonNode::asString).toList();
    if (required.isEmpty()) {
      return "an object";
    }
    return "an object with required "
        + (required.size() == 1 ? "field " : "fields ")
        + String.join(", ", required);
  }

  private static String alternatives(List<String> labels) {
    return switch (labels.size()) {
      case 0 -> "the shape declared in the grant schema";
      case 1 -> labels.getFirst();
      case 2 -> String.join(" or ", labels);
      default ->
          String.join(", ", labels.subList(0, labels.size() - 1)) + ", or " + labels.getLast();
    };
  }
}
