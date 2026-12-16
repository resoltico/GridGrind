package dev.erst.gridgrind.core.limits;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import dev.erst.gridgrind.core.model.value.ExcelDateSystem;
import dev.erst.gridgrind.core.model.value.TemporalSemantics;
import dev.erst.gridgrind.core.problem.FieldValidationMediaRule;
import dev.erst.gridgrind.core.problem.FieldValidationProblem;
import dev.erst.gridgrind.core.problem.GridGrindProblemCode;
import dev.erst.gridgrind.core.problem.ValueInvariantException;
import java.util.HashSet;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

/** Checks stable catalog identity and machine-readable problem references. */
class LimitTest {
  @Test
  void everyDocumentedIdentityHasOneCompleteEntry() throws IllegalAccessException {
    var declared =
        java.util.Arrays.stream(Limit.class.getFields())
            .filter(field -> field.getType() == Limit.class)
            .filter(field -> java.lang.reflect.Modifier.isStatic(field.getModifiers()))
            .toList();
    for (var field : declared) {
      assertTrue(Limit.all().contains((Limit) field.get(null)), field.getName());
    }
    assertEquals(declared.size(), Limit.all().size());
    var ids = new HashSet<String>();
    for (Limit limit : Limit.all()) {
      assertTrue(ids.add(limit.id()), limit.id());
      assertTrue(limit.id().matches("LIM-[0-9]{3}[A-Z]?"), limit.id());
      assertTrue(!limit.title().isBlank() && !limit.value().isBlank(), limit.id());
      for (String code : limit.problemCodes()) GridGrindProblemCode.valueOf(code);
      assertEquals(limit, Limit.find(limit.id()).orElseThrow());
    }
    assertTrue(Limit.find("unknown").isEmpty());
  }

  @Test
  void numericPublicationUsesTheEnforcementValues() {
    assertEquals(Limit.MAX_READ_CELLS + " cells", Limit.CELL_RETURNING_READ_COUNT.value());
    assertEquals((Limit.MAX_ROW_INDEX + 1) + " rows", Limit.MAXIMUM_ROWS_PER_WORKSHEET.value());
    assertEquals(
        (Limit.MAX_COLUMN_INDEX + 1) + " columns", Limit.MAXIMUM_COLUMNS_PER_WORKSHEET.value());
    assertEquals("LIM-006A", Limit.STEP_ID_TOKEN_SHAPE.id());
  }

  @ParameterizedTest
  @ValueSource(
      strings = {
        Limit.ID_AUTHORED_MEDIA_BYTES,
        Limit.ID_AUTHORED_MEDIA_TOTAL_BYTES,
        Limit.ID_MEDIA_INSPECTION_BYTES,
        Limit.ID_MEDIA_RASTER_PIXELS,
        Limit.ID_MEDIA_EXPANDED_BYTES,
        Limit.ID_MEDIA_STRUCTURE_RECORDS,
        Limit.ID_MEDIA_CONTAINER_DEPTH,
        Limit.ID_EPS_SYNTAX_TOKENS,
        Limit.ID_EPS_SYNTAX_DEPTH
      })
  void mediaTemplateMatchesTheValidationMessage(String id) {
    String field = "image";
    var problem =
        FieldValidationProblem.detached(field, FieldValidationMediaRule.RESOURCE_LIMIT, id);
    String rendered =
        Limit.find(id)
            .orElseThrow()
            .messageTemplate()
            .replace("{fieldName}", field)
            .replace("{limit}", id);
    assertEquals(problem.message(), rendered);
  }

  @Test
  void civilDateTemplateMatchesTheSharedDateBoundaryRefusal() {
    var minimum = ExcelDateSystem.WINDOWS_1900.minimumDate();
    var refusal =
        assertThrows(
            ValueInvariantException.class,
            () -> TemporalSemantics.requireDateShape(minimum.minusDays(1)));
    String rendered =
        Limit.TEMPORAL_CIVIL_DOMAIN
            .messageTemplate()
            .replace("{fieldName}", "DATE")
            .replace("{minimum}", minimum.toString())
            .replace("{maximum}", ExcelDateSystem.MAXIMUM_DATE.toString());
    assertEquals(refusal.getMessage(), rendered);
  }

  @Test
  void workbookCoordinateAndStyleCeilingsMatchTheEstablishedXlsxContract() {
    assertEquals(1_048_575, Limit.MAX_ROW_INDEX);
    assertEquals(16_383, Limit.MAX_COLUMN_INDEX);
    assertEquals(64_000, Limit.MAX_CELL_STYLES);
  }
}
