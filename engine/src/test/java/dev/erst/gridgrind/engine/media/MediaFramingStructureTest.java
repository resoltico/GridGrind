package dev.erst.gridgrind.engine.media;

import static org.junit.jupiter.api.Assertions.*;

import dev.erst.gridgrind.core.problem.FieldValidationMediaRule;
import dev.erst.gridgrind.core.problem.FieldValidationProblem;
import dev.erst.gridgrind.core.problem.InvalidRequestException;
import dev.erst.gridgrind.core.source.BinaryContent;
import dev.erst.gridgrind.core.vocabulary.ExcelPictureFormat;
import java.nio.charset.StandardCharsets;
import java.util.Arrays;
import org.junit.jupiter.api.Test;

/**
 * A grammar floor accepts legal blank/control-only streams while refusing genuinely missing data.
 */
class MediaFramingStructureTest {
  @Test
  @SuppressWarnings("PMD.AvoidInstantiatingObjectsInLoops")
  // Each bounded case requires independent immutable input/ownership or budget state.
  void everyFormatRequiresItsOwnNecessaryStructureBeyondAMagicPrefix() throws Exception {
    for (var format : ExcelPictureFormat.values()) {
      String suffix = format.name().toLowerCase(java.util.Locale.ROOT);
      byte[] valid = AuthoredImageAdmissionTest.fixture("valid." + suffix);
      byte[] incomplete = incompleteFixture(format, valid);
      assertFalse(Arrays.equals(valid, incomplete));
      var failure =
          assertThrows(
              InvalidRequestException.class,
              () -> AuthoredImageAdmission.admitNative(format, new BinaryContent(incomplete)),
              format.name());
      assertEquals(
          FieldValidationMediaRule.FORMAT_STRUCTURE,
          ((FieldValidationProblem) failure.requestProblem()).rule());
    }
  }

  @Test
  @SuppressWarnings("PMD.AvoidInstantiatingObjectsInLoops")
  // Each bounded case requires independent immutable input/ownership or budget state.
  void standardBlankAndControlOnlyVariantsDoNotNeedRasterDecodingOrAnInventedEof()
      throws Exception {
    var fixtures =
        java.util.Map.of(
            "blank.eps", ExcelPictureFormat.EPS,
            "control-only.gif", ExcelPictureFormat.GIF,
            "blank.wmf", ExcelPictureFormat.WMF,
            "blank-v1.pict", ExcelPictureFormat.PICT,
            "blank-v2.pict", ExcelPictureFormat.PICT);
    for (var fixture : fixtures.entrySet()) {
      String file = fixture.getKey();
      ExcelPictureFormat format = fixture.getValue();
      var source = new BinaryContent(AuthoredImageAdmissionTest.fixture(file));
      assertDoesNotThrow(() -> AuthoredImageAdmission.admitNative(format, source), file);
    }
  }

  private static byte[] incompleteFixture(ExcelPictureFormat format, byte[] valid) {
    if (format == ExcelPictureFormat.EPS) {
      String source = new String(valid, StandardCharsets.US_ASCII);
      return source.replace("%%BoundingBox: 0 0 3 2\n", "").getBytes(StandardCharsets.US_ASCII);
    }
    return Arrays.copyOf(valid, valid.length / 2);
  }
}
