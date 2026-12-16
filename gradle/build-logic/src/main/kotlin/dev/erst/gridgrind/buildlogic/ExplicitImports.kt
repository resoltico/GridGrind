package dev.erst.gridgrind.buildlogic

import com.sun.source.tree.MemberSelectTree
import com.sun.source.util.JavacTask
import com.sun.source.util.Trees
import java.io.File
import java.nio.charset.StandardCharsets
import javax.tools.DiagnosticCollector
import javax.tools.JavaFileObject
import javax.tools.ToolProvider
import org.jetbrains.kotlin.lexer.KotlinLexer
import org.jetbrains.kotlin.lexer.KtTokens

/** Parses import directives without treating comments or literal text as source code. */
internal fun wildcardImports(repository: File, sourceRoots: List<File>): List<String> {
    val sources = sourceRoots.flatMap { it.walkTopDown().filter(File::isFile).toList() }.distinct()
    return (javaWildcardImports(repository, sources.filter { it.extension == "java" }) +
        sources.filter { it.extension == "kt" }.flatMap { kotlinWildcardImports(repository, it) })
        .sorted()
}

private fun javaWildcardImports(repository: File, files: List<File>): List<String> {
    if (files.isEmpty()) return emptyList()
    val compiler = checkNotNull(ToolProvider.getSystemJavaCompiler()) {
        "Explicit Java import verification requires a JDK."
    }
    val diagnostics = DiagnosticCollector<JavaFileObject>()
    return compiler.getStandardFileManager(diagnostics, null, StandardCharsets.UTF_8).use { manager ->
        val task = compiler.getTask(
            null, manager, diagnostics, listOf("-proc:none"), null,
            manager.getJavaFileObjectsFromFiles(files),
        ) as JavacTask
        val positions = Trees.instance(task).sourcePositions
        task.parse().flatMap { unit ->
            val file = File(unit.sourceFile.toUri()).relativeTo(repository).invariantSeparatorsPath
            unit.imports.filter { (it.qualifiedIdentifier as? MemberSelectTree)?.identifier?.contentEquals("*") == true }.map { directive ->
                val line = unit.lineMap.getLineNumber(positions.getStartPosition(directive))
                "$file:$line: ${directive.toString().trim()}"
            }
        }
    }
}

private fun kotlinWildcardImports(repository: File, source: File): List<String> = buildList {
    val text = source.readText()
    val file = source.relativeTo(repository).invariantSeparatorsPath
    val lexer = KotlinLexer()
    val directive = KotlinLexer()
    lexer.start(text)
    var previousEnd = 0
    var previousWasSemicolon = false
    var line = 1
    var countedUntil = 0
    while (lexer.tokenType != null) {
        if (!KtTokens.WHITE_SPACE_OR_COMMENT_BIT_SET.contains(lexer.tokenType)) {
            val start = lexer.tokenStart
            val startsDirective = previousEnd == 0 || previousWasSemicolon ||
                (previousEnd until start).any { text[it] == '\n' || text[it] == '\r' }
            if (startsDirective && lexer.tokenType == KtTokens.IDENTIFIER &&
                lexer.tokenText == "import" && directive.isWildcardImport(text, start)
            ) {
                while (countedUntil < start) {
                    val current = text[countedUntil++]
                    if (current == '\n' || (current == '\r' && text.getOrNull(countedUntil) != '\n')) {
                        line++
                    }
                }
                add("$file:$line: wildcard import")
            }
            previousEnd = lexer.tokenEnd
            previousWasSemicolon = lexer.tokenType == KtTokens.SEMICOLON
        }
        lexer.advance()
    }
}

private fun KotlinLexer.isWildcardImport(text: String, start: Int): Boolean {
    start(text, start, text.length)
    advancePastTrivia()
    while (tokenType == KtTokens.IDENTIFIER) {
        advancePastTrivia()
        if (tokenType != KtTokens.DOT) return false
        advancePastTrivia()
        if (tokenType == KtTokens.MUL) return true
    }
    return false
}

private fun KotlinLexer.advancePastTrivia() {
    advance()
    while (tokenType != null && KtTokens.WHITE_SPACE_OR_COMMENT_BIT_SET.contains(tokenType)) {
        advance()
    }
}
