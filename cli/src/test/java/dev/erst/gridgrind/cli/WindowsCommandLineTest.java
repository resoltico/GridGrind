package dev.erst.gridgrind.cli;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertTimeoutPreemptively;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.time.Duration;
import java.util.ArrayList;
import java.util.List;
import java.util.Optional;
import java.util.concurrent.atomic.AtomicInteger;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.MethodSource;

/** Splitting and recovery of Windows command-line arguments narrowed by the Java launcher. */
class WindowsCommandLineTest {
  private static final String JAVA = "\"C:\\GridGrind\\runtime\\bin\\java.exe\"";
  private static final String JAR = "\"C:\\GridGrind\\bin\\..\\lib\\gridgrind.jar\"";
  private static final String CJK = "\u7f3a\u5931";

  /** Code page 1252 narrowing for the test alphabet: CJK becomes '?', ASCII is exact. */
  private static String cp1252(String value) {
    return value
        .codePoints()
        .map(c -> c < 0x80 ? c : '?')
        .collect(StringBuilder::new, StringBuilder::appendCodePoint, StringBuilder::append)
        .toString();
  }

  @Test
  void splitsWithMicrosoftRuntimeRules() {
    assertEquals(
        List.of("C:\\a b\\java.exe", "-jar", "x.jar", "C:\\x y\\f.json", "a\"b", "c\\\\", "d\\e"),
        WindowsCommandLine.split(
            "\"C:\\a b\\java.exe\" -jar x.jar \"C:\\x y\\f.json\" a\\\"b \"c\\\\\\\\\" d\\e"));
    assertEquals(
        List.of("p", "say \"hi\"", ""), WindowsCommandLine.split("p \"say \"\"hi\"\"\" \"\""));
    assertEquals(List.of("p", "a", "b"), WindowsCommandLine.split("p\ta  \t b  "));
  }

  @Test
  void findsApplicationArgumentsOnlyAfterJarWithSelfContainedOptions() {
    assertEquals(
        Optional.of(List.of("run", "--pretty")),
        WindowsCommandLine.applicationArguments(
            List.of(
                "java", "--enable-native-access=ALL-UNNAMED", "-jar", "g.jar", "run", "--pretty")));
    assertEquals(
        Optional.empty(),
        WindowsCommandLine.applicationArguments(List.of("java", "-cp", "x", "Main", "run")));
    assertEquals(
        Optional.empty(), WindowsCommandLine.applicationArguments(List.of("java", "-jar")));
  }

  @Test
  void recoversCjkArgumentsThatTheLauncherNarrowed() {
    var outcome =
        WindowsCommandLine.recover(
            new String[] {"doctor", "--request", "C:\\x y\\??.json"},
            JAVA + " -jar " + JAR + " doctor --request \"C:\\x y\\" + CJK + ".json\"",
            WindowsCommandLineTest::cp1252,
            1252);

    assertEquals(
        List.of("doctor", "--request", "C:\\x y\\" + CJK + ".json"),
        assertInstanceOf(WindowsCommandLine.Arguments.class, outcome).values());
  }

  /** Unquoted, the narrowed ??.json matched an unrelated file, the intended file, or both. */
  static List<List<String>> launcherExpansions() {
    return List.of(
        List.of("C:\\d\\xy.json"),
        List.of("C:\\d\\" + CJK + ".json"),
        List.of("C:\\d\\AB.json", "C:\\d\\" + CJK + ".json"));
  }

  @ParameterizedTest
  @MethodSource("launcherExpansions")
  void recoversNarrowedArgumentsThatTheLauncherExpandedToFileNames(List<String> expansion) {
    List<String> delivered = new ArrayList<>(List.of("doctor", "--request"));
    delivered.addAll(expansion);
    delivered.add("--pretty");

    var outcome =
        WindowsCommandLine.recover(
            delivered.toArray(String[]::new),
            JAVA + " -jar " + JAR + " doctor --request C:\\d\\" + CJK + ".json --pretty",
            WindowsCommandLineTest::cp1252,
            1252);

    assertEquals(
        List.of("doctor", "--request", "C:\\d\\" + CJK + ".json", "--pretty"),
        assertInstanceOf(WindowsCommandLine.Arguments.class, outcome).values());
  }

  @Test
  void keepsTheLaunchersExpansionOfExactWildcardsBesideNarrowedArguments() {
    var outcome =
        WindowsCommandLine.recover(
            new String[] {"a.json", "b.json", CJK},
            JAVA + " -jar " + JAR + " *.json " + CJK,
            WindowsCommandLineTest::cp1252,
            1252);

    assertEquals(
        List.of("a.json", "b.json", CJK),
        assertInstanceOf(WindowsCommandLine.Arguments.class, outcome).values());
  }

  @Test
  void refusesWhenNoSingleAlignmentExplainsTheDeliveredArguments() {
    String command = JAVA + " -jar " + JAR + " doctor --request C:\\d\\" + CJK + ".json";
    // Not the narrowed text nor a file in the named directory.
    var unexplained =
        WindowsCommandLine.recover(
            new String[] {"doctor", "--request", "C:\\e\\xy.json"},
            command,
            WindowsCommandLineTest::cp1252,
            1252);
    // The exact wildcard could have produced one or two of the names before the narrowed one.
    var ambiguous =
        WindowsCommandLine.recover(
            new String[] {"ab.json", "ac.json", "xy.json"},
            JAVA + " -jar " + JAR + " a*.json " + CJK + ".json",
            WindowsCommandLineTest::cp1252,
            1252);

    var refused = assertInstanceOf(WindowsCommandLine.Refused.class, unexplained);
    assertTrue(refused.message().contains("code page 1252"));
    assertInstanceOf(WindowsCommandLine.Refused.class, ambiguous);
  }

  @Test
  void matchesExpansionsByDirectoryTextAndCaseInsensitiveFileName() {
    assertTrue(WindowsCommandLine.matchesExpansion("C:\\d\\??.json", "C:\\d\\Xy.JSON"));
    assertTrue(WindowsCommandLine.matchesExpansion("d/*.json", "d/" + CJK + ".json"));
    assertFalse(WindowsCommandLine.matchesExpansion("C:\\d\\??.json", "C:\\d\\xyz.json"));
    assertFalse(WindowsCommandLine.matchesExpansion("C:\\d\\??.json", "C:\\e\\xy.json"));
    assertFalse(WindowsCommandLine.matchesExpansion("C:\\??\\a.json", "C:\\xy\\a.json"));
  }

  @Test
  void keepsDeliveredArgumentsWhenTheOriginalTextIsExact() {
    // ASCII wildcard expansion by the launcher is unchanged behavior.
    var outcome =
        WindowsCommandLine.recover(
            new String[] {"doctor", "--request", "a.json", "b.json"},
            JAVA + " -jar " + JAR + " doctor --request *.json",
            WindowsCommandLineTest::cp1252,
            1252);

    assertEquals(
        List.of("doctor", "--request", "a.json", "b.json"),
        assertInstanceOf(WindowsCommandLine.Arguments.class, outcome).values());
  }

  @Test
  void keepsDeliveredArgumentsForOtherLaunchShapes() {
    var outcome =
        WindowsCommandLine.recover(
            new String[] {"run"},
            JAVA + " -cp g.jar dev.erst.gridgrind.cli.App run",
            WindowsCommandLineTest::cp1252,
            1252);

    assertEquals(
        List.of("run"), assertInstanceOf(WindowsCommandLine.Arguments.class, outcome).values());
  }

  @Test
  void alignsManyExpandedArgumentsWithoutCombinatorialSearch() {
    assertAlignmentWorkBound(12, 40);
  }

  @Test
  void boundsTheSearchWhenSeveralArgumentsExpandToTheSameNames() {
    // Small enough to run the negative control with memoization disabled.
    assertAlignmentWorkBound(5, 4);
  }

  private static void assertAlignmentWorkBound(int arguments, int namesPerArgument) {
    List<String> names = new ArrayList<>();
    for (int index = 0; index < namesPerArgument; index++) {
      names.add(String.format("x%d.json", index % 10));
    }
    StringBuilder command = new StringBuilder(JAVA + " -jar " + JAR);
    List<String> delivered = new ArrayList<>();
    List<String> expected = new ArrayList<>();
    for (int argument = 0; argument < arguments; argument++) {
      command.append(' ').append(CJK).append(".json");
      delivered.addAll(names);
      expected.add(CJK + ".json");
    }

    var expansionChecks = new AtomicInteger();
    var outcome =
        WindowsCommandLine.recover(
            delivered.toArray(String[]::new),
            command.toString(),
            WindowsCommandLineTest::cp1252,
            1252,
            (pattern, name) -> {
              expansionChecks.incrementAndGet();
              return WindowsCommandLine.matchesExpansion(pattern, name);
            });

    assertEquals(expected, assertInstanceOf(WindowsCommandLine.Arguments.class, outcome).values());
    // For each original argument, a position with k remaining names tests at most k extensions.
    long count = delivered.size();
    long bound = arguments * count * (count + 1) / 2;
    int observed = expansionChecks.get();
    assertTrue(observed > 0 && observed <= bound, () -> observed + " checks, bound " + bound);
  }

  @Test
  void matchesWildcardsLikeTheLauncherInLinearTime() {
    assertTrue(WindowsCommandLine.matchesExpansion("*.json", "a.json"));
    assertTrue(WindowsCommandLine.matchesExpansion("a*b*c", "aXXbYYc"));
    assertTrue(WindowsCommandLine.matchesExpansion("**", ""));
    assertFalse(WindowsCommandLine.matchesExpansion("a*b", "aXXc"));
    assertFalse(WindowsCommandLine.matchesExpansion("?", ""));
    String name = "a".repeat(200);
    assertFalse(
        assertTimeoutPreemptively(
            Duration.ofSeconds(5),
            () -> WindowsCommandLine.matchesExpansion("*a*a*a*a*a*a*a*a*a*a*b", name)));
  }
}
