package dev.erst.gridgrind.buildlogic;

import static org.junit.jupiter.api.Assertions.assertTrue;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import org.gradle.testkit.runner.GradleRunner;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

/** Exercises root source gates through their normal Gradle entry points. */
class GridGrindRootConventionsPluginTest {
  @TempDir Path root;

  @BeforeEach
  void configureFixture() throws IOException {
    Files.createDirectories(root.resolve("gradle/pmd"));
    Files.createDirectories(root.resolve("gradle/build-logic"));
    Files.createDirectories(root.resolve("module"));
    Files.writeString(
        root.resolve("settings.gradle.kts"),
        """
        rootProject.name = "root-fixture"
        include("module")
        includeBuild("gradle/build-logic") { name = "build-logic" }
        """);
    Files.writeString(
        root.resolve("gradle/build-logic/settings.gradle"), "rootProject.name = 'build-logic'\n");
    Files.writeString(root.resolve("gradle/build-logic/build.gradle"), "tasks.register('test')\n");
    Files.writeString(root.resolve("module/build.gradle"), "plugins { id 'base' }\n");
    Files.writeString(
        root.resolve("build.gradle"), "plugins { id 'gridgrind.root-conventions' }\n");
    Files.writeString(
        root.resolve("gradle.properties"),
        "group=example\nversion=0.0.0-dev\ngridgrindDescription=Fixture\n");
    Path repository = Path.of(System.getProperty("gridgrind.repository.root"));
    Files.copy(
        repository.resolve("gradle/libs.versions.toml"), root.resolve("gradle/libs.versions.toml"));
    for (String name : java.util.List.of("ruleset.xml", "test-ruleset.xml")) {
      Files.writeString(
          root.resolve("gradle/pmd/" + name),
          "<ruleset name=\"fixture\" xmlns=\"http://pmd.sourceforge.net/ruleset/2.0.0\" />");
    }
  }

  @Test
  void buildSrcGateReusesConfigurationAndRejectsOnlyOwnedBuildDirectories() throws IOException {
    // Generated output is not an owned Gradle project and must not broaden this gate's scope.
    Files.createDirectories(root.resolve("build/generated/buildSrc"));
    runner("verifyNoLegacyBuildSrc").build();
    var cached = runner("verifyNoLegacyBuildSrc").build();
    assertTrue(cached.getOutput().contains("Reusing configuration cache."), cached.getOutput());
    Files.createDirectories(root.resolve("module/buildSrc"));
    var rejected = runner("verifyNoLegacyBuildSrc").buildAndFail();
    assertTrue(
        rejected.getOutput().contains("Legacy buildSrc directories are forbidden"),
        rejected.getOutput());
    assertTrue(rejected.getOutput().contains("module/buildSrc"), rejected.getOutput());
    assertTrue(
        rejected.getOutput().contains(":verifyNoLegacyBuildSrc FAILED"), rejected.getOutput());
  }

  @Test
  void explicitImportsRecognizeJavaAndKotlinSyntax() throws IOException {
    Path java = root.resolve("src/referenceTooling/java/ImportExample.java");
    Path kotlin = root.resolve("gradle/build-logic/src/main/kotlin/ImportExample.kt");
    Files.createDirectories(java.getParent());
    Files.createDirectories(kotlin.getParent());
    Files.writeString(
        java,
        "import java.util.List;\n"
            + "class ImportExample { String example = \"\"\"\nimport java.util.*;\n\"\"\"; }\n");
    Files.writeString(
        kotlin,
        "package import\n/* outer /* nested */ import java.util.* */\n"
            + "import java.util.List\nval example = \"\"\"\nimport java.util.*\n\"\"\"\n");
    runner("verifyExplicitImports").build();

    Files.writeString(
        java,
        "import java.util.*; // trailing comment\nimport static java.util.Collections."
            + "\\"
            + "u002a;\n");
    Files.writeString(kotlin, "package import\nimport java.util.*\nimport java.util./* comment */*\n");
    String output = runner("verifyExplicitImports").buildAndFail().getOutput();
    assertTrue(output.contains("ImportExample.java:1:"), output);
    assertTrue(output.contains("ImportExample.java:2:"), output);
    assertTrue(output.contains("ImportExample.kt:2:"), output);
    assertTrue(output.contains("ImportExample.kt:3:"), output);
  }

  private GradleRunner runner(String task) {
    return GradleRunner.create()
        .withProjectDir(root.toFile())
        .withPluginClasspath()
        .withArguments(task, "--configuration-cache", "--max-workers=1", "--no-watch-fs");
  }
}
