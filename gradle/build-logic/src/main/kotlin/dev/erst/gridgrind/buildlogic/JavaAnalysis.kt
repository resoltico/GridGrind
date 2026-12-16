package dev.erst.gridgrind.buildlogic

import net.ltgt.gradle.errorprone.CheckSeverity
import net.ltgt.gradle.errorprone.errorprone
import org.gradle.api.Action
import org.gradle.api.Project
import org.gradle.api.plugins.quality.Pmd
import org.gradle.api.plugins.quality.PmdExtension
import org.gradle.api.tasks.compile.JavaCompile
import org.gradle.jvm.toolchain.JavaLanguageVersion
import org.gradle.jvm.toolchain.JavaToolchainService
import org.gradle.kotlin.dsl.configure
import org.gradle.kotlin.dsl.getByType

/** Configures the compiler checks and PMD for first-party Java source sets. */
internal fun Project.configureJavaAnalysis(
    repositoryLayout: GridGrindRepositoryLayout,
    gridgrindJavaVersion: Int,
) {
    pluginManager.apply("net.ltgt.errorprone")
    pluginManager.apply("pmd")
    val libs = versionCatalog()
    val gridgrindJavaTargetVersion =
        providers.gradleProperty("gridgrindJavaTargetVersion").map(String::toInt).get()
    val testPmdTasks = setOf("pmdTest", "pmdParityTest", "pmdArchitectureTest")

    dependencies.constraints {
        add("errorprone", libs.findLibrary("guava").get().get())
        for (library in listOf("commons-text", "commons-lang3", "errorprone-annotations")) {
            add("pmd", libs.findLibrary(library).get().get())
        }
    }
    dependencies.add("errorprone", libs.findLibrary("errorprone-core").get().get())
    dependencies.add("errorprone", libs.findLibrary("nullaway").get().get())
    val pmdJavaRuntime = extensions.getByType<JavaToolchainService>().launcherFor {
        languageVersion.set(JavaLanguageVersion.of(gridgrindJavaVersion))
    }.map { launcher -> launcher.metadata.installationPath.file("lib/jrt-fs.jar") }
    dependencies.add("pmdAux", files(pmdJavaRuntime))

    extensions.configure<PmdExtension> {
        toolVersion = libs.findVersion("pmd").get().requiredVersion
        isConsoleOutput = true
        isIgnoreFailures = false
        rulesMinimumPriority.set(3)
        setRuleSetFiles(files(repositoryLayout.productionPmdRuleset))
        setRuleSets(emptyList())
    }

    tasks.withType(JavaCompile::class.java).configureEach(
        object : Action<JavaCompile> {
            override fun execute(javaCompile: JavaCompile) {
                javaCompile.options.release.set(gridgrindJavaTargetVersion)
                javaCompile.options.errorprone.disableWarningsInGeneratedCode.set(true)
                javaCompile.options.errorprone.check("NullAway", CheckSeverity.ERROR)
                javaCompile.options.errorprone.option("NullAway:OnlyNullMarked", "true")
                javaCompile.options.errorprone.option("NullAway:JSpecifyMode", "true")
                javaCompile.options.errorprone.error(
                    "BadImport",
                    "BoxedPrimitiveConstructor",
                    "CheckReturnValue",
                    "EqualsIncompatibleType",
                    "JavaLangClash",
                    "MissingCasesInEnumSwitch",
                    "MissingOverride",
                    "ReferenceEquality",
                    "StringCaseLocaleUsage",
                )
                if (javaCompile.name.lowercase().contains("test")) {
                    javaCompile.options.errorprone.disable("NullAway")
                }
            }
        },
    )

    tasks.withType(Pmd::class.java).configureEach(
        object : Action<Pmd> {
            override fun execute(pmd: Pmd) {
                pmd.reports.xml.required.set(true)
                pmd.reports.html.required.set(true)
            }
        },
    )

    tasks.withType(Pmd::class.java)
        .matching { task -> task.name in testPmdTasks }
        .configureEach(
            object : Action<Pmd> {
                override fun execute(pmd: Pmd) {
                    pmd.ruleSetFiles = files(repositoryLayout.testPmdRuleset)
                    pmd.ruleSets = emptyList()
                }
            },
        )
}
