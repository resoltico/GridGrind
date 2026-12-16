package dev.erst.gridgrind.json.intake;

import dev.erst.gridgrind.core.problem.RequestIntake;
import dev.erst.gridgrind.json.codec.GridGrindJsonMapperSupport;

/** Owns bounded analysis and binding of request fragments. */
public final class GridGrindRequestDecoder {
  private GridGrindRequestDecoder() {}

  /** Collects independently bound request fragments and ordered findings. */
  public static RequestIntake analyze(byte[] bytes) {
    GridGrindJsonMapperSupport.requireSupportedRequestLength(bytes.length);
    return RequestStructuralAnalyzer.analyze(bytes);
  }
}
