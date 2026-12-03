package dev.erst.gridgrind.testing;

/** Delivers a test fixture's chosen exception through a callback's normal failure path. */
public final class InjectedFailure {
  private InjectedFailure() {}

  /** Throws the supplied exception from a fixture callback, preserving its identity. */
  public static <T, E extends Throwable> T raiseInjectedFailure(E failure) throws E {
    throw failure;
  }
}
