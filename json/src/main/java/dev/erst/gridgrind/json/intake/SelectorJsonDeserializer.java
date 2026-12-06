package dev.erst.gridgrind.json.intake;

import dev.erst.gridgrind.core.plan.Selector;
import tools.jackson.core.JsonParser;
import tools.jackson.databind.DeserializationContext;
import tools.jackson.databind.ValueDeserializer;

/** Decodes the authored selector carried by a step diagnostic. */
public final class SelectorJsonDeserializer extends ValueDeserializer<Selector> {
  @Override
  public Selector deserialize(JsonParser parser, DeserializationContext context) {
    return WorkbookStepJsonTargetSupport.deserializeTarget(
        parser.readValueAsTree(), parser, "target");
  }
}
