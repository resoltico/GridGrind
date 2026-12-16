plugins {
    id("gridgrind.root-conventions")
    id("gridgrind.fuzz-conventions")
}

for (suite in listOf("containerTest", "devcontainerTest")) {
    tasks.register(suite) {
        group = "verification"
        dependsOn(":cli:" + suite)
    }
}

val referenceTooling = sourceSets.create("referenceTooling")
dependencies {
    add(referenceTooling.implementationConfigurationName, project(":core"))
    add(referenceTooling.implementationConfigurationName, project(":json"))
    add(referenceTooling.implementationConfigurationName, libs.jackson.databind)
}
extensions.configure<com.diffplug.gradle.spotless.SpotlessExtension> {
    format("referenceTooling", com.diffplug.gradle.spotless.JavaExtension::class.java) {
        target("src/referenceTooling/java/**/*.java")
        googleJavaFormat(libs.versions.google.java.format.get())
        formatAnnotations()
    }
}

for (operation in listOf("generateReferenceDocs", "verifyGeneratedDocs", "writeRepositoryExamples")) {
    tasks.register<JavaExec>(operation) {
        group = if (operation == "verifyGeneratedDocs") "verification" else "documentation"
        classpath = referenceTooling.runtimeClasspath
        mainModule = "dev.erst.gridgrind.tooling"
        val writer = if (operation == "writeRepositoryExamples") "ExampleRequestFixturesWriter" else "ReferenceDocumentsWriter"
        mainClass = "dev.erst.gridgrind.tooling.$writer"
        args(rootDir.absolutePath, if (operation == "verifyGeneratedDocs") "--verify" else "--write")
    }
}
val referenceWriters = listOf(":generateReferenceDocs", ":writeRepositoryExamples")
tasks.named("verifyGeneratedDocs") {
    mustRunAfter(referenceWriters)
}
tasks.named("spotlessCheck") {
    mustRunAfter(referenceWriters)
}
project(":json").tasks.withType<Test>().configureEach {
    mustRunAfter(referenceWriters)
}
project(":cli").tasks.withType<Test>().configureEach {
    if (name == "test" || name == "documentationTest") mustRunAfter(referenceWriters)
}

tasks.named("check") {
    dependsOn("verifyGeneratedDocs", "pmdReferenceTooling")
}
