plugins {
    `java-library`
    id("gridgrind.java-conventions")
}

description = "JSON codecs and tolerant request intake"

dependencies {
    constraints {
        testImplementation(libs.snakeyaml.engine)
    }
    api(project(":core"))
    implementation(libs.jackson.annotations)
    implementation(libs.jackson.databind)
    testImplementation(testFixtures(project(":engine")))
    testImplementation(libs.junit.jupiter)
    testImplementation(libs.json.schema.validator)
    testImplementation(libs.poi.ooxml)
    testImplementation(libs.poi.ooxml.full)
    testRuntimeOnly(libs.junit.platform.launcher)
    testRuntimeOnly(libs.log4j.core)
}

tasks.withType<Test>().configureEach {
    if (System.getProperty("os.name").startsWith("Windows")) {
        jvmArgs("--enable-native-access=ALL-UNNAMED")
    }
    systemProperty("gridgrind.root.dir", rootProject.projectDir.absolutePath)
    inputs.dir(rootProject.layout.projectDirectory.dir("examples")).withPropertyName("exampleRequests")
    inputs.dir(rootProject.layout.projectDirectory.dir("docs/reference/schema")).withPropertyName("schemaReferences")
}

// PIT discovers tests from class directories; include their production runtime as well.
configurations.create("mutationTests") {
    isCanBeConsumed = true
    isCanBeResolved = false
    extendsFrom(configurations.testImplementation.get(), configurations.testRuntimeOnly.get())
    attributes {
        attribute(Usage.USAGE_ATTRIBUTE, objects.named(Usage.JAVA_RUNTIME))
        attribute(Category.CATEGORY_ATTRIBUTE, objects.named(Category.LIBRARY))
        attribute(LibraryElements.LIBRARY_ELEMENTS_ATTRIBUTE, objects.named(LibraryElements.CLASSES))
    }
    listOf(sourceSets.main.get(), sourceSets.test.get()).forEach { sourceSet ->
        sourceSet.output.classesDirs.forEach { directory ->
            outgoing.artifact(directory) {
                builtBy(tasks.named(sourceSet.classesTaskName))
            }
        }
    }
}
