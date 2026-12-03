package dev.erst.gridgrind.testing;

/** Scopes test fixture cleanup that cannot throw a checked exception. */
@FunctionalInterface
public interface TestCleanup extends AutoCloseable {
  @Override
  void close();
}
