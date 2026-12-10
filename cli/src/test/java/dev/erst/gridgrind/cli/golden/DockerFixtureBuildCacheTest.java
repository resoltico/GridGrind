package dev.erst.gridgrind.cli.golden;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Imports a filled build cache, fills an empty one, and refuses ambiguous cache locations. */
class DockerFixtureBuildCacheTest {
  @Test
  void buildsWithoutACacheUnlessOneIsRequested() {
    assertEquals(List.of(), DockerFixture.buildCacheOptions(""));
  }

  @Test
  void fillsAnEmptyCacheWithoutFailingTheBuildOnExportErrors(@TempDir Path directory) {
    Path cache = directory.resolve("cache");
    assertEquals(
        List.of("--cache-to", "type=local,mode=max,ignore-error=true,dest=" + cache),
        DockerFixture.buildCacheOptions(cache.toString()));
  }

  @Test
  void fillsAnExistingDirectoryThatHoldsNoCache(@TempDir Path directory) {
    assertEquals(
        List.of("--cache-to", "type=local,mode=max,ignore-error=true,dest=" + directory),
        DockerFixture.buildCacheOptions(directory.toString()));
  }

  @Test
  void importsAFilledCacheWithoutRewritingIt(@TempDir Path directory) throws Exception {
    Files.writeString(directory.resolve("index.json"), "{}");
    assertEquals(
        List.of("--cache-from", "type=local,src=" + directory),
        DockerFixture.buildCacheOptions(directory.toString()));
  }

  @Test
  void refusesRelativeOrCommaSeparatedLocations(@TempDir Path directory) {
    assertThrows(IllegalArgumentException.class, () -> DockerFixture.buildCacheOptions("cache"));
    assertThrows(
        IllegalArgumentException.class,
        () -> DockerFixture.buildCacheOptions(directory + ",type=registry"));
  }
}
