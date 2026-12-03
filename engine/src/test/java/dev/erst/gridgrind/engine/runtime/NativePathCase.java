package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.util.Arrays;
import org.junit.jupiter.api.DynamicTest;
import org.junit.jupiter.api.function.Executable;

/** Selects one named test case from the native filesystem facts of its fixture. */
record NativePathCase(boolean applicable, String name, Executable assertions) {
  static DynamicTest select(NativePathCase... cases) {
    var applicable = Arrays.stream(cases).filter(NativePathCase::applicable).toList();
    assertEquals(1, applicable.size());
    var selected = applicable.getFirst();
    return DynamicTest.dynamicTest(selected.name(), selected.assertions());
  }
}
