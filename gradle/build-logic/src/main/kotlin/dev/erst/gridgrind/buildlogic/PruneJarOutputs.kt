package dev.erst.gridgrind.buildlogic

import java.nio.file.Files
import org.gradle.api.Action
import org.gradle.api.Task
import org.gradle.jvm.tasks.Jar

/** Removes superseded archives inside the executing archive task's output directory. */
internal class PruneJarOutputs : Action<Task> {
    override fun execute(task: Task) {
        val jar = task as Jar
        val directory = jar.destinationDirectory.get().asFile.toPath()
        val expected = jar.archiveFileName.get()
        if (!Files.isDirectory(directory)) return
        Files.list(directory).use { children ->
            children
                .filter { Files.isRegularFile(it) }
                .filter { it.fileName.toString().endsWith(".jar") }
                .filter { it.fileName.toString() != expected }
                .forEach { Files.deleteIfExists(it) }
        }
    }
}
