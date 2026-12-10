import dev.erst.gridgrind.buildlogic.VerifyRuntimeLegalInventoryTask
import dev.erst.gridgrind.buildlogic.GenerateRuntimeMavenMetadataTask
import dev.erst.gridgrind.buildlogic.RuntimeMavenComponent
import dev.erst.gridgrind.buildlogic.WriteRuntimeComponentInventoryTask
import org.gradle.api.artifacts.component.ModuleComponentIdentifier
import org.gradle.api.artifacts.component.ProjectComponentIdentifier
import org.gradle.api.file.DuplicatesStrategy

plugins {
    application
    id("gridgrind.java-conventions")
    alias(libs.plugins.shadow)
}

val distributions = the<org.gradle.api.distribution.DistributionContainer>()
val packagedLegalFileNames =
    listOf(
        "LICENSE",
        "PROJECT-NOTICE.md",
        "LICENSE-COMMERCIAL.md",
        "NOTICE",
        "PATENTS.md",
        "LICENSE-APACHE-2.0",
        "LICENSE-BSD-2-CLAUSE",
        "LICENSE-BSD-3-CLAUSE",
    )
val packagedLegalFiles = files(packagedLegalFileNames.map(rootProject::file))
val reviewedRuntimeArtifactNames =
    setOf(
        "SparseBitSet-1.3.jar",
        "bcpkix-jdk18on-1.87.jar",
        "bcprov-jdk18on-1.87.jar",
        "bcutil-jdk18on-1.87.jar",
        "commons-codec-1.23.0.jar",
        "commons-collections4-4.6.0.jar",
        "commons-compress-1.28.0.jar",
        "commons-io-2.22.0.jar",
        "commons-lang3-3.22.0.jar",
        "commons-math3-3.6.1.jar",
        "curvesapi-1.08.jar",
        "jackson-annotations-2.23.jar",
        "jackson-core-3.3.0.jar",
        "jackson-databind-3.3.0.jar",
        "jakarta.activation-api-2.1.4.jar",
        "jakarta.xml.bind-api-4.0.5.jar",
        "log4j-api-2.26.1.jar",
        "log4j-core-2.26.1.jar",
        "log4j-slf4j2-impl-2.26.1.jar",
        "poi-6.0.0.jar",
        "poi-ooxml-6.0.0.jar",
        "poi-ooxml-full-6.0.0.jar",
        "poi-ooxml-lite-6.0.0.jar",
        "slf4j-api-2.0.20.jar",
        "stax2-api-4.3.2.jar",
        "woodstox-core-7.3.0.jar",
        "xmlbeans-5.4.1.jar",
        "xmlsec-4.0.4.jar",
    )
val reviewedNoticeMarkers =
    setOf(
        "Apache POI 6.0.0",
        "Apache XMLBeans 5.4.1",
        "Apache Log4j API 2.26.1",
        "Apache Santuario - XML Security for Java 4.0.4",
        "Apache Commons Codec 1.23.0",
        "Apache Commons Collections 4.6.0",
        "Apache Commons Compress 1.28.0",
        "Apache Commons IO 2.22.0",
        "Apache Commons Lang 3.22.0",
        "Apache Commons Math 3.6.1",
        "Apache POI CustomXMLMappings.xlsx test data",
        "Jackson Databind 3.3.0, Jackson Core 3.3.0, and Jackson Annotations 2.23",
        "SparseBitSet 1.3",
        "Woodstox Core 7.3.0",
        "Woodstox 7.3.0 Shaded Components",
        "ISO-RELAX 20090621",
        "RELAX NG datatype API 20020414",
        "The Apache Software License, Version 1.1",
        "Bouncy Castle (bcpkix-jdk18on 1.87, bcprov-jdk18on 1.87, bcutil-jdk18on 1.87)",
        "SLF4J API 2.0.20",
        "Stax2 API 4.3.2",
        "Jakarta Activation API 2.1.4",
        "Jakarta XML Binding API 4.0.5",
        "CurvesAPI 1.08",
        "Boost Software License, Version 1.0",
    )

description = "CLI transport adapter for the GridGrind protocol"


dependencies {
    constraints {
        // Log4j compile-only publisher annotations use the audited contributor pins.
        compileOnly(libs.bnd.annotations)
        compileOnly(libs.errorprone.annotations)
        compileOnly(libs.osgi.resource)
    }
    testImplementation(testFixtures(project(":core")))
    implementation(project(":json"))
    implementation(project(":engine"))
    implementation(libs.jackson.databind)
    testImplementation(libs.junit.jupiter)
    testImplementation(libs.poi.ooxml)
    testRuntimeOnly(libs.junit.platform.launcher)
    implementation(libs.log4j.core)
    runtimeOnly(libs.log4j.slf4j2.impl)
}

val runtimeClasspathConfiguration = configurations.named("runtimeClasspath")
val externalRuntimeArtifactCollection =
    runtimeClasspathConfiguration.get().incoming.artifactView {
        componentFilter { component -> component is ModuleComponentIdentifier }
    }.artifacts
val externalRuntimeArtifacts = externalRuntimeArtifactCollection.artifactFiles
val externalRuntimeComponents = externalRuntimeArtifactCollection.resolvedArtifacts.map { artifacts ->
    artifacts.map { artifact ->
        val id = artifact.id.componentIdentifier as ModuleComponentIdentifier
        RuntimeMavenComponent(id.group, id.module, id.version, artifact.file)
    }.sortedBy { "${it.group}:${it.artifact}:${it.version}:${it.file.name}" }
}
val generateRuntimeMavenMetadata = tasks.register<GenerateRuntimeMavenMetadataTask>("generateRuntimeMavenMetadata") {
    group = "distribution"
    description = "Supplies missing Maven identity metadata for the actual bundled runtime components"
    components.set(externalRuntimeComponents)
    outputDirectory.set(layout.buildDirectory.dir("generated/runtime-maven-metadata"))
}
val nativeProviderProject = project(":native-provider")
val nativeRuntimeArtifacts = runtimeClasspathConfiguration.get().incoming.artifactView {
    componentFilter { component ->
        component is ProjectComponentIdentifier && component.projectPath == ":native-provider"
    }
}.artifacts.artifactFiles
val writeRuntimeComponentInventory = tasks.register<WriteRuntimeComponentInventoryTask>("writeRuntimeComponentInventory") {
    group = "distribution"
    description = "Writes actual resolved runtime components for prepared artifact and SBOM verification"
    components.set(externalRuntimeComponents)
    legalFiles.set(packagedLegalFileNames)
    nativeCapsule.set(layout.file(nativeRuntimeArtifacts.elements.map { elements ->
        require(elements.size == 1) { "Expected exactly one consumed native provider capsule" }
        elements.single().asFile
    }))
    nativeGroup.set(nativeProviderProject.group.toString())
    nativeArtifact.set(nativeProviderProject.name)
    nativeVersion.set(nativeProviderProject.version.toString())
    inventoryFile.set(layout.buildDirectory.file("runtime-component-inventory.json"))
    resolvedFilesFile.set(layout.buildDirectory.file("runtime-component-files.json"))
}
val verifyRuntimeLegalInventory =
    tasks.register<VerifyRuntimeLegalInventoryTask>("verifyRuntimeLegalInventory") {
        group = "verification"
        description = "Fails when the packaged runtime graph or its audited NOTICE inventory drifts"
        runtimeArtifacts.from(externalRuntimeArtifacts)
        auditedRuntimeArtifactNames.set(reviewedRuntimeArtifactNames)
        auditedNoticeMarkers.set(reviewedNoticeMarkers)
        noticeFile.set(rootProject.layout.projectDirectory.file("NOTICE"))
    }

tasks.named("check") {
    dependsOn(verifyRuntimeLegalInventory)
}

application {
    mainClass = "dev.erst.gridgrind.cli.App"
    applicationDefaultJvmArgs = listOf("--enable-native-access=ALL-UNNAMED")
}

class NamedModulePath(@get:Classpath val modules: FileCollection) : CommandLineArgumentProvider {
    override fun asArguments(): Iterable<String> = listOf("--module-path", modules.asPath)
}

// The POI graph needs its automatic commons.math3 module and one schema module.
val namedCliRuntime = files(tasks.named<Jar>("jar"), configurations.runtimeClasspath).filter {
    !it.name.startsWith("poi-ooxml-lite-")
}
for ((taskName, grantNative) in listOf("qualifyNamedCli" to true, "qualifyNamedCliWithoutNativeAccess" to false)) {
    tasks.register<JavaExec>(taskName) {
        group = "verification"
        description = "Launches the CLI as a named module under Java 27 denial flags."
        mainModule = "dev.erst.gridgrind.cli"
        mainClass.set(application.mainClass)
        jvmArgumentProviders.add(NamedModulePath(namedCliRuntime))
        jvmArgs("--illegal-native-access=deny", "--illegal-final-field-mutation=deny")
        if (grantNative) jvmArgs("--enable-native-access=dev.erst.gridgrind.cli")
    }
}

distributions.named("shadow") {
    distributionBaseName.set("gridgrind")
    contents {
        from(packagedLegalFiles)
    }
}

tasks.named<JavaExec>("run") {
    workingDir = rootProject.projectDir
}

tasks.named<org.gradle.jvm.application.tasks.CreateStartScripts>("startScripts") {
    enabled = false
}

tasks.named<org.gradle.jvm.application.tasks.CreateStartScripts>("startShadowScripts") {
    applicationName = "gridgrind"
}

tasks.named<Sync>("installDist") {
    enabled = false
}

tasks.named("distZip") {
    enabled = false
}

tasks.named("distTar") {
    enabled = false
}

tasks.named<Test>("test") {
    testLogging.exceptionFormat = org.gradle.api.tasks.testing.logging.TestExceptionFormat.FULL
    dependsOn("shadowJar", "installShadowDist", "shadowDistZip", "shadowDistTar")
    inputs.files(tasks.named("shadowJar"), tasks.named("installShadowDist"), tasks.named("shadowDistZip"), tasks.named("shadowDistTar"))
        .withPropertyName("deliveredArtifacts")
    inputs.dir(rootProject.layout.projectDirectory.dir("examples")).withPropertyName("repositoryExamples")
    inputs.files(rootProject.file("README.md"), rootProject.file("docs/EXECUTION_MODEL.md"), rootProject.file("docs/QUICK_START.md"))
        .withPropertyName("hostGuidance")
    useJUnitPlatform { excludeTags("container", "devcontainer", "documentation") }
    systemProperty("gridgrind.repository", rootProject.projectDir.absolutePath)
    systemProperty("gridgrind.test.expectedVersion", providers.gradleProperty("version").get())
    systemProperty("gridgrind.golden.update", providers.gradleProperty("golden.update").getOrElse("false"))
}

tasks.named<com.github.jengelman.gradle.plugins.shadow.tasks.ShadowJar>("shadowJar") {
    // Keep local UP-TO-DATE reuse without retaining another bundled dependency copy per revision.
    outputs.doNotCacheIf("Bundled JARs are inexpensive to assemble and expensive to cache per revision") { true }
    dependsOn(verifyRuntimeLegalInventory)
    from(generateRuntimeMavenMetadata.flatMap { it.outputDirectory })
    archiveBaseName = "gridgrind"
    archiveVersion = ""
    archiveClassifier = ""

    // Merge ServiceLoader registrations from all bundled JARs.
    filesMatching("META-INF/services/**") {
        duplicatesStrategy = DuplicatesStrategy.INCLUDE
    }
    mergeServiceFiles()
    failOnDuplicateEntries = true

    // Exclude per-dependency META-INF license and notice files to prevent conflicts
    // and silent overwrites. GridGrind bundles its own curated NOTICE plus the
    // project-owned license texts for all bundled dependency license families.
    exclude("META-INF/LICENSE", "META-INF/LICENSE.txt", "META-INF/LICENSE.md")
    exclude("META-INF/NOTICE", "META-INF/NOTICE.txt", "META-INF/NOTICE.md")
    exclude("META-INF/DEPENDENCIES")
    // These unused shaded build/interactive-tool artifacts have separate, ambiguous terms.
    // Keep runtime providers and Maven provenance properties; neither needs these entries.
    exclude("com/ctc/wstx/shaded/msv_core/datatype/xsd/CommandLineTester.class")
    exclude("META-INF/maven/com.sun.xml.bind.jaxb/isorelax/pom.xml")

    // Bundle the curated attribution notice and license texts into META-INF/.
    // LICENSE and PROJECT-NOTICE.md identify AGPL-3.0-only for GridGrind's original code.
    // The Apache, BSD 2-Clause, and component-specific BSD 3-Clause files cover all bundled
    // third-party license families not reproduced directly in NOTICE.
    packagedLegalFileNames.forEach { legalFileName ->
        from(rootProject.file(legalFileName)) { into("META-INF") }
    }

    manifest {
        attributes(
            "Implementation-Title" to "GridGrind",
            "Implementation-Version" to project.version,
            "Implementation-Vendor" to "Ervins Strauhmanis",
            "Implementation-License" to "Multiple; see META-INF/NOTICE",
            "Enable-Native-Access" to "ALL-UNNAMED",
        )
    }
}

tasks.named<ProcessResources>("processResources") {
    val description: String = providers.gradleProperty("gridgrindDescription").get()
    val version: String = providers.gradleProperty("version").get()
    inputs.property("gridgrindDescription", description)
    inputs.property("gridgrindVersion", version)
    filesMatching("gridgrind.properties") {
        expand(
            mapOf(
                "gridgrindDescription" to description,
                "gridgrindVersion" to version,
            )
        )
    }
    from(rootProject.file("examples")) {
        include("*-assets/**")
        into("gridgrind/recipe-assets")
    }
    from(packagedLegalFiles) {
        into("licenses")
    }
}

tasks.named("assemble") {
    dependsOn("shadowJar")
}

val hostTestSources = the<org.gradle.api.plugins.JavaPluginExtension>().sourceSets.named("test")
for (suite in listOf("container", "devcontainer")) {
    tasks.register<Test>(suite + "Test") {
        group = "verification"
        description = "Explicit Docker-backed " + suite + " verification."
        dependsOn("testClasses")
        testClassesDirs = hostTestSources.get().output.classesDirs
        classpath = hostTestSources.get().runtimeClasspath
        useJUnitPlatform { includeTags(suite) }
        if (suite == "container") {
            val borrowedImage = providers.gradleProperty("containerImage").orElse("").get()
            if (borrowedImage.isBlank()) dependsOn("shadowJar")
            systemProperty("gridgrind.container.image", borrowedImage)
            systemProperty("gridgrind.container.platform", providers.gradleProperty("containerPlatform").orElse("").get())
        }
        systemProperty("gridgrind.container.buildCache", providers.gradleProperty("containerBuildCache").orElse("").get())
        systemProperty("gridgrind.repository", rootProject.projectDir.absolutePath)
        extensions.configure<org.gradle.testing.jacoco.plugins.JacocoTaskExtension> { isEnabled = false }
        outputs.upToDateWhen { false }
        outputs.cacheIf { false }
    }
}

val documentationTest = tasks.register<Test>("documentationTest") {
    group = "verification"
    description = "Validates handwritten JSON examples and local documentation links."
    dependsOn("testClasses")
    testClassesDirs = hostTestSources.get().output.classesDirs
    classpath = hostTestSources.get().runtimeClasspath
    useJUnitPlatform { includeTags("documentation") }
    systemProperty("gridgrind.repository", rootProject.projectDir.absolutePath)
    inputs.dir(rootProject.layout.projectDirectory.dir("docs")).withPropertyName("documentation")
    inputs.files(rootProject.file("README.md"), rootProject.file("CHANGELOG.md"), rootProject.file("CHANGELOG_ARCHIVE.md"), rootProject.file("PATENTS.md"), rootProject.file("core/VOCABULARY.md"))
        .withPropertyName("entryDocuments")
    extensions.configure<org.gradle.testing.jacoco.plugins.JacocoTaskExtension> { isEnabled = false }
}
tasks.named("check") { dependsOn(documentationTest) }

// Atomic workspace publication uses the JDK foreign-function API for OS no-clobber rename.
tasks.withType<Test>().configureEach {
    jvmArgs("--enable-native-access=ALL-UNNAMED", "--illegal-native-access=deny", "--illegal-final-field-mutation=deny")
}
