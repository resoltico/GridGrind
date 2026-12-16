package dev.erst.gridgrind.buildlogic

import com.diffplug.gradle.spotless.SpotlessExtension
import java.io.File
import org.gradle.api.Action
import org.gradle.api.Plugin
import org.gradle.api.Project
import org.gradle.api.artifacts.VersionCatalogsExtension
import org.gradle.api.plugins.JavaPluginExtension
import org.gradle.api.tasks.testing.Test
import org.gradle.api.tasks.testing.junitplatform.JUnitPlatformOptions
import org.gradle.language.base.plugins.LifecycleBasePlugin
import org.gradle.api.tasks.bundling.AbstractArchiveTask
import org.gradle.api.tasks.bundling.Jar
import org.gradle.jvm.toolchain.JavaLanguageVersion
import org.gradle.kotlin.dsl.configure
import org.gradle.kotlin.dsl.register
import org.gradle.kotlin.dsl.getByType
import org.gradle.testing.jacoco.plugins.JacocoPluginExtension
import org.gradle.testing.jacoco.plugins.JacocoTaskExtension
import org.gradle.testing.jacoco.tasks.JacocoReport

class GridGrindJavaConventionsPlugin : Plugin<Project> {
    override fun apply(project: Project) {
        with(project) {
            pluginManager.apply("java-base")
            pluginManager.apply("jacoco")
            pluginManager.apply("com.diffplug.spotless")

            configureGridGrindRepositories()

            configureFormatterDependencies()

            val libs = extensions.getByType<VersionCatalogsExtension>().named("libs")
            val repositoryLayout = GridGrindRepositoryLayout.locate(this)
            val gridgrindJavaVersion =
                providers.gradleProperty("gridgrindJavaVersion").map(String::toInt).get()
            configureJavaAnalysis(repositoryLayout, gridgrindJavaVersion)
            val expectedArchiveNames = objects.listProperty(String::class.java)
            val pruneJarOutputs =
                tasks.register<PruneJarOutputsTask>("pruneJarOutputs") { val pruneTask = this
                    pruneTask.expectedArchiveFileNames.set(expectedArchiveNames)
                    pruneTask.outputs.upToDateWhen { false }
                    pruneTask.libsDirectory.set(layout.buildDirectory.dir("libs"))
                }

            pluginManager.withPlugin("java") {
                val javaExtension = extensions.getByType(JavaPluginExtension::class.java)
                javaExtension.toolchain.languageVersion.set(JavaLanguageVersion.of(gridgrindJavaVersion))
                javaExtension.modularity.inferModulePath.set(true)
                javaExtension.withSourcesJar()
                dependencies.add(
                    "testRuntimeOnly",
                    libs.findLibrary("junit-platform-launcher").get().get(),
                )
                dependencies.add(
                    "compileOnly",
                    libs.findLibrary("jspecify").get().get(),
                )

                val mainSourceSet = javaExtension.sourceSets.named("main")
                val hasOwnTestSources =
                    javaExtension.sourceSets.named("test").map { sourceSet ->
                        sourceSet.allSource.files.any(File::isFile)
                    }
                val coverageClasses =
                    mainSourceSet.map { sourceSet ->
                        sourceSet.output.classesDirs.asFileTree.matching { val patternFilterable = this
                            patternFilterable.exclude("module-info.class")
                        }
                    }

                tasks.named("jacocoTestReport", JacocoReport::class.java).configure(
                    object : Action<JacocoReport> {
                        override fun execute(report: JacocoReport) {
                            report.onlyIf("project has first-party test sources") {
                                hasOwnTestSources.get()
                            }
                            report.sourceDirectories.setFrom(mainSourceSet.map { it.allJava.srcDirs })
                            report.classDirectories.setFrom(coverageClasses)
                        }
                    },
                )
            }

            dependencies.constraints {
                for (library in listOf("bnd-annotations", "osgi-resource", "commons-lang3", "errorprone-annotations", "jspecify")) {
                    add("testImplementation", libs.findLibrary(library).get().get())
                }
            }

            extensions.configure<SpotlessExtension> {
                java { val formatExtension = this
                    formatExtension.target("src/*/java/**/*.java")
                    formatExtension.googleJavaFormat(
                        libs.findVersion("google-java-format").get().requiredVersion,
                    )
                    formatExtension.formatAnnotations()
                }
            }

            tasks.withType(AbstractArchiveTask::class.java).configureEach { val archive = this
                archive.isPreserveFileTimestamps = false
                archive.isReproducibleFileOrder = true
            }

            tasks.withType(Jar::class.java).configureEach(
                object : Action<Jar> {
                    override fun execute(jar: Jar) {
                        expectedArchiveNames.add(jar.archiveFileName)
                        jar.dependsOn(pruneJarOutputs)
                        if (jar.name != "shadowJar") {
                            jar.from(repositoryLayout.repositoryRoot.resolve("LICENSE")) {
                                into("META-INF")
                            }
                        }
                        jar.manifest.attributes(
                            mapOf(
                                "Implementation-Title" to project.name,
                                "Implementation-Version" to project.version,
                                "Implementation-Vendor" to "Ervins Strauhmanis",
                                "Implementation-License" to "AGPL-3.0-only",
                            ),
                        )
                    }
                },
            )

            tasks.withType(Test::class.java).configureEach(
                object : Action<Test> {
                    override fun execute(test: Test) {
                        val jacocoDestinationFile = jacocoExecutionDataFile(test)
                        val jacoco = test.extensions.getByType(JacocoTaskExtension::class.java)
                        jacoco.destinationFile = jacocoDestinationFile
                        test.outputs.file(jacocoDestinationFile)
                        // Reuse execution data only with the test task's unchanged inputs/output.
                        test.doFirst {
                            jacocoDestinationFile.parentFile.mkdirs()
                            if (jacocoDestinationFile.exists()) {
                                jacocoDestinationFile.delete()
                            }
                        }
                        test.useJUnitPlatform()
                        // Keep Windows-only cases out of discovery on other hosts.
                        if (!System.getProperty("os.name").startsWith("Windows")) {
                            (test.options as JUnitPlatformOptions).excludeTags("windows-only")
                        }

                        val progressPulseEnabled =
                            providers.environmentVariable("GRIDGRIND_TEST_PULSE")
                                .map { it == "1" }
                                .orElse(false)
                                .get()
                        if (progressPulseEnabled) {
                            val progressPulseIntervalMillis =
                                providers.environmentVariable("GRIDGRIND_TEST_PULSE_INTERVAL_MS")
                                    .map(String::toLong)
                                    .orElse(15_000L)
                                    .get()
                            val pulseTaskPath = test.path
                            val pulseProjectPath = project.path
                            test.doFirst {
                                test.addTestListener(
                                    GradleTestPulseListener(
                                        logger = test.logger,
                                        taskPath = pulseTaskPath,
                                        projectPath = pulseProjectPath,
                                        pulseIntervalMillis = progressPulseIntervalMillis,
                                    ),
                                )
                            }
                        }
                    }
                },
            )

            extensions.configure<JacocoPluginExtension> {
                toolVersion = libs.findVersion("jacoco").get().requiredVersion
            }

            tasks.named("jacocoTestReport", JacocoReport::class.java).configure(
                object : Action<JacocoReport> {
                    override fun execute(report: JacocoReport) {
                        report.dependsOn(coverageTestTasks())
                        report.executionData.from(
                            coverageTestTasks().map { testTask ->
                                testTask.extensions.getByType(JacocoTaskExtension::class.java).destinationFile
                            },
                        )
                        report.reports.xml.required.set(true)
                        report.reports.html.required.set(true)
                    }
                },
            )

            tasks.named("check").configure { val checkTask = this
                checkTask.dependsOn("spotlessCheck")
                checkTask.dependsOn("jacocoTestReport")
            }
        }
    }

    private fun jacocoExecutionDataFile(test: Test): File =
        test.project.layout.buildDirectory.file("jacoco/${test.name}.exec").get().asFile

}
