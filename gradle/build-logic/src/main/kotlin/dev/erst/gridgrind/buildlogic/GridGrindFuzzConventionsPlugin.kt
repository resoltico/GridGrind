package dev.erst.gridgrind.buildlogic

import com.diffplug.gradle.spotless.SpotlessExtension
import org.gradle.api.Plugin
import org.gradle.api.Project
import org.gradle.api.plugins.JavaPluginExtension
import org.gradle.api.plugins.quality.Pmd
import org.gradle.api.tasks.SourceSetContainer
import org.gradle.api.tasks.testing.Test
import org.gradle.jvm.toolchain.JavaLanguageVersion
import org.gradle.kotlin.dsl.configure
import org.gradle.kotlin.dsl.getByType
import org.gradle.kotlin.dsl.register
import org.gradle.testing.jacoco.plugins.JacocoTaskExtension

/** Root-owned deterministic replay and explicitly requested standalone fuzzing. */
class GridGrindFuzzConventionsPlugin : Plugin<Project> {
    override fun apply(project: Project) {
        with(project) {
            pluginManager.apply("java")
            configureFormatterDependencies()

            val libs = versionCatalog()
            val javaVersion = providers.gradleProperty("gridgrindJavaVersion").map(String::toInt).get()
            extensions.getByType<JavaPluginExtension>().toolchain.languageVersion.set(
                JavaLanguageVersion.of(javaVersion),
            )
            val repositoryLayout = GridGrindRepositoryLayout.locate(this)
            configureJavaAnalysis(repositoryLayout, javaVersion)
            val fuzz = extensions.getByType<SourceSetContainer>().create("fuzz")
            fun ownerRepairClasspath(name: String, module: String, producer: String) = configurations.create(name) {
                isCanBeConsumed = false
                isCanBeResolved = true
                attributes.attribute(NativeProviderVariants.REPAIR_MODULE, module)
            }.also { configuration ->
                dependencies.add(configuration.name, dependencies.project(mapOf("path" to ":native-provider", "configuration" to producer)))
            }
            val poiOwnerClasses = ownerRepairClasspath("fuzzPoiNativeCompile", NativeProviderVariants.POI_MODULE, "poiCompileElements")
            val ooxmlOwnerClasses = ownerRepairClasspath("fuzzOoxmlNativeCompile", NativeProviderVariants.OOXML_MODULE, "ooxmlCompileElements")
            // Low-level fuzz owners need the same explicit native view as engine unit tests.
            // Stock-parent capsule qualification remains in the separate public native suites.
            val nativeOwnerClasses = files(poiOwnerClasses, ooxmlOwnerClasses)
            fuzz.compileClasspath = nativeOwnerClasses + fuzz.compileClasspath
            fuzz.runtimeClasspath = nativeOwnerClasses + fuzz.runtimeClasspath
            val instrumentation = configurations.create("fuzzInstrumentation") {
                isTransitive = false
            }
            dependencies.constraints {
                for (library in listOf("bnd-annotations", "osgi-resource", "commons-lang3", "errorprone-annotations", "jspecify")) {
                    add(fuzz.implementationConfigurationName, libs.findLibrary(library).get().get())
                }
            }
            dependencies.apply {
                add("fuzzInstrumentation", libs.findLibrary("jqf-instrument").get())
                add(fuzz.implementationConfigurationName, libs.findBundle("jqf-tooling").get())
                add(fuzz.implementationConfigurationName, project(":engine"))
                add(fuzz.implementationConfigurationName, project(":json"))
                add(fuzz.implementationConfigurationName, platform(libs.findLibrary("junit-bom").get()))
                for (library in listOf("junit-jupiter", "jspecify", "poi-ooxml", "poi-ooxml-full", "jackson-databind", "xmlsec", "bcpkix", "bcprov", "bcutil", "slf4j-api")) {
                    add(fuzz.implementationConfigurationName, libs.findLibrary(library).get())
                }
                for (library in listOf("junit-platform-launcher", "log4j-core", "log4j-slf4j2-impl")) {
                    add(fuzz.runtimeOnlyConfigurationName, libs.findLibrary(library).get())
                }
            }
            configure<SpotlessExtension> {
                java {
                    target("src/fuzz/java/**/*.java")
                    googleJavaFormat(libs.findVersion("google-java-format").get().requiredVersion)

                    formatAnnotations()
                }
            }
            val replayTemporary = layout.buildDirectory.dir("tmp/fuzzReplay").get().asFile
            val replay = tasks.register<Test>("fuzzReplay") {
                group = "verification"
                description = "Runs committed seeds and generator/invariant regressions without active fuzzing."
                testClassesDirs = fuzz.output.classesDirs
                classpath = fuzz.runtimeClasspath
                useJUnitPlatform()
                systemProperty("java.io.tmpdir", replayTemporary.absolutePath)
                doFirst {
                    check(!replayTemporary.exists() || replayTemporary.deleteRecursively()) { "Cannot reset fuzz replay scratch: $replayTemporary" }
                    check(replayTemporary.mkdirs()) { "Cannot create fuzz replay scratch: $replayTemporary" }
                }
                systemProperty("gridgrind.fuzz.seeds", layout.projectDirectory.dir("src/fuzz/resources/seeds").asFile.absolutePath)
                inputs.dir(layout.projectDirectory.dir("src/fuzz/resources/seeds"))
                extensions.configure<JacocoTaskExtension> { isEnabled = false }
            }
            val pmdFuzz = tasks.named("pmdFuzz", Pmd::class.java) {
                ruleSetFiles = files(repositoryLayout.repositoryRoot.resolve("gradle/pmd/fuzz-ruleset.xml"))
                ruleSets = emptyList()
            }
            tasks.named("check") { dependsOn(replay, pmdFuzz) }

            val preparedInstrumentation = tasks.register<PrepareFuzzInstrumentation>("prepareFuzzInstrumentation") {
                upstreamJar.set(layout.file(instrumentation.elements.map { it.single().asFile }))
                agentJar.set(layout.buildDirectory.file("fuzz/instrumentation/jqf-instrument.jar"))
            }
            val selectedHarness = providers.gradleProperty("harness").orElse("").get()
            tasks.register<FuzzTask>("fuzz") {
                group = "verification"
                description = "Actively fuzzes one explicitly selected harness; bounded, opt-in, never part of check."
                dependsOn(fuzz.classesTaskName, preparedInstrumentation)
                classpath = fuzz.runtimeClasspath.minus(instrumentation).plus(files(preparedInstrumentation.flatMap { it.agentJar }))
                mainClass.set("dev.erst.gridgrind.fuzz.CoverageFuzzing")
                instrumentationAgent.from(preparedInstrumentation.flatMap { it.agentJar })
                harness.set(selectedHarness)
                seconds.set(providers.gradleProperty("fuzzSeconds").orElse("60").map(String::toInt))
                timeout.set(seconds.map { java.time.Duration.ofSeconds(it.toLong() + 10L) })
                runs.set(providers.gradleProperty("fuzzRuns").orElse("10000").map(String::toInt))
                maxInputBytes.set(providers.gradleProperty("fuzzMaxInputBytes").orElse("32768").map(String::toInt))
                seeds.set(layout.projectDirectory.dir("src/fuzz/resources/seeds/" + selectedHarness))
                workspace.set(layout.buildDirectory.dir("fuzz"))
            }
        }
    }
}
