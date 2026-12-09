package dev.erst.gridgrind.cli;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;
import java.util.function.UnaryOperator;

/**
 * Recovers the arguments that the Windows Java launcher narrowed to the active ANSI code page.
 *
 * <p>The vendor {@code java.exe} converts its UTF-16 command line to the ANSI code page before
 * building {@code main}'s arguments, so text outside that page becomes {@code ?}. An unquoted
 * argument with such text then becomes a wildcard pattern, which the launcher replaces with the
 * matching file names when any exist. Windows keeps the original UTF-16 command line. GridGrind
 * splits it with the launcher's rules and aligns each original argument with what the launcher
 * delivered for it: its narrowed text, or the file names matching that text. Arguments narrowed
 * without loss keep what the launcher delivered, including its wildcard expansion; narrowed
 * arguments take their original text. GridGrind refuses when no alignment, or more than one result,
 * explains the delivered arguments.
 */
final class WindowsCommandLine {
  private WindowsCommandLine() {}

  /** The arguments GridGrind should run with, or a refusal naming the active code page. */
  sealed interface Outcome permits Arguments, Refused {}

  /** Arguments that equal the caller's original text. */
  record Arguments(List<String> values) implements Outcome {
    Arguments {
      values = List.copyOf(values);
    }
  }

  /** The original text cannot be established. */
  record Refused(int codePage) implements Outcome {
    /** Returns the refusal shared with the native Windows launcher. */
    String message() {
      return "the bundled Java runtime cannot represent a command-line path or argument in"
          + " Windows ANSI code page "
          + codePage
          + ". Use paths and arguments supported by that code page";
    }
  }

  /**
   * Chooses GridGrind's arguments.
   *
   * @param delivered arguments that the Java launcher passed to {@code main}
   * @param wideCommandLine the process's UTF-16 command line
   * @param narrow the launcher's conversion of one argument to the ANSI code page and back
   * @param codePage the active ANSI code page, for the refusal
   */
  static Outcome recover(
      String[] delivered, String wideCommandLine, UnaryOperator<String> narrow, int codePage) {
    Objects.requireNonNull(delivered, "delivered must not be null");
    Objects.requireNonNull(narrow, "narrow must not be null");
    List<String> received = Arrays.asList(delivered);
    Optional<List<String>> original =
        applicationArguments(split(Objects.requireNonNull(wideCommandLine, "wideCommandLine")));
    if (original.isEmpty()) {
      return new Arguments(received);
    }
    List<String> originals = original.get();
    List<String> narrowed = originals.stream().map(narrow).toList();
    if (narrowed.equals(originals)) {
      return new Arguments(received);
    }
    Set<List<String>> results = new LinkedHashSet<>();
    align(originals, narrowed, received, 0, 0, new ArrayList<>(), results);
    return results.size() == 1 ? new Arguments(results.iterator().next()) : new Refused(codePage);
  }

  private static void align(
      List<String> originals,
      List<String> narrowed,
      List<String> received,
      int next,
      int consumed,
      List<String> chosen,
      Set<List<String>> results) {
    if (results.size() > 1) {
      return;
    }
    if (next == originals.size()) {
      if (consumed == received.size()) {
        results.add(List.copyOf(chosen));
      }
      return;
    }
    String text = originals.get(next);
    String pattern = narrowed.get(next);
    boolean lossy = !pattern.equals(text);
    int mark = chosen.size();
    if (consumed < received.size()
        && (received.get(consumed).equals(pattern) || received.get(consumed).equals(text))) {
      chosen.add(lossy ? text : received.get(consumed));
      align(originals, narrowed, received, next + 1, consumed + 1, chosen, results);
      chosen.subList(mark, chosen.size()).clear();
    }
    for (int end = consumed + 1;
        end <= received.size() && matchesExpansion(pattern, received.get(end - 1));
        end++) {
      if (lossy) {
        chosen.add(text);
      } else {
        chosen.addAll(received.subList(consumed, end));
      }
      align(originals, narrowed, received, next + 1, end, chosen, results);
      chosen.subList(mark, chosen.size()).clear();
    }
  }

  /**
   * Returns whether {@code name} can be one of the launcher's expansions of {@code pattern}: the
   * same directory text, and a file name matching the pattern's {@code ?} and {@code *} without
   * regard to case.
   */
  static boolean matchesExpansion(String pattern, String name) {
    int patternSlash = lastSeparator(pattern);
    int nameSlash = lastSeparator(name);
    String fileName = pattern.substring(patternSlash + 1);
    if (fileName.indexOf('?') < 0 && fileName.indexOf('*') < 0) {
      return false;
    }
    return pattern.substring(0, patternSlash + 1).equals(name.substring(0, nameSlash + 1))
        && glob(
            fileName.codePoints().toArray(),
            0,
            name.substring(nameSlash + 1).codePoints().toArray(),
            0);
  }

  private static boolean glob(int[] pattern, int p, int[] name, int n) {
    if (p == pattern.length) {
      return n == name.length;
    }
    if (pattern[p] == '*') {
      for (int skip = n; skip <= name.length; skip++) {
        if (glob(pattern, p + 1, name, skip)) {
          return true;
        }
      }
      return false;
    }
    return n < name.length
        && (pattern[p] == '?' || sameIgnoringCase(pattern[p], name[n]))
        && glob(pattern, p + 1, name, n + 1);
  }

  private static boolean sameIgnoringCase(int left, int right) {
    return left == right
        || Character.toUpperCase(left) == Character.toUpperCase(right)
        || Character.toLowerCase(left) == Character.toLowerCase(right);
  }

  private static int lastSeparator(String value) {
    return Math.max(value.lastIndexOf('\\'), value.lastIndexOf('/'));
  }

  /**
   * Returns the arguments after {@code -jar <file>} when every earlier token is a self-contained
   * launcher option, or empty when the command line has another shape.
   */
  static Optional<List<String>> applicationArguments(List<String> tokens) {
    for (int index = 1; index < tokens.size(); index++) {
      String token = tokens.get(index);
      if ("-jar".equals(token)) {
        return index + 1 < tokens.size()
            ? Optional.of(List.copyOf(tokens.subList(index + 2, tokens.size())))
            : Optional.empty();
      }
      if (!token.startsWith("-")) {
        return Optional.empty();
      }
    }
    return Optional.empty();
  }

  /**
   * Splits a Windows command line as the Microsoft C runtime does: the program name ends at the
   * closing quote or first blank; in arguments, {@code 2n} backslashes before a quote become {@code
   * n} and the quote toggles quoting, {@code 2n+1} become {@code n} and a literal quote, and a
   * doubled quote inside quotes is a literal quote.
   */
  static List<String> split(String commandLine) {
    var scanner = new Scanner(commandLine);
    List<String> tokens = new ArrayList<>();
    tokens.add(scanner.programName());
    while (scanner.skipBlanks()) {
      tokens.add(scanner.argument());
    }
    return List.copyOf(tokens);
  }

  /** A position in a command line being split. */
  private static final class Scanner {
    private static final char BACKSLASH = (char) 0x5c;
    private static final char TAB = (char) 0x09;
    private final String text;
    private int index;

    Scanner(String text) {
      this.text = text;
    }

    String programName() {
      boolean quoted = at('"');
      if (quoted) {
        index++;
      }
      int start = index;
      while (index < text.length() && (quoted ? !at('"') : !atBlank())) {
        index++;
      }
      String name = text.substring(start, index);
      if (quoted && index < text.length()) {
        index++;
      }
      return name;
    }

    boolean skipBlanks() {
      while (atBlank()) {
        index++;
      }
      return index < text.length();
    }

    String argument() {
      var value = new StringBuilder();
      boolean quoted = false;
      while (index < text.length() && (quoted || !atBlank())) {
        if (at(BACKSLASH)) {
          backslashes(value);
        } else if (at('"') && quoted && text.startsWith("\"\"", index)) {
          value.append('"');
          index += 2;
        } else if (at('"')) {
          quoted = !quoted;
          index++;
        } else {
          value.append(text.charAt(index));
          index++;
        }
      }
      return value.toString();
    }

    private void backslashes(StringBuilder value) {
      int start = index;
      while (at(BACKSLASH)) {
        index++;
      }
      int count = index - start;
      if (!at('"')) {
        value.repeat(BACKSLASH, count);
        return;
      }
      value.repeat(BACKSLASH, count / 2);
      if (count % 2 == 1) {
        value.append('"');
        index++;
      }
    }

    private boolean at(char value) {
      return index < text.length() && text.charAt(index) == value;
    }

    private boolean atBlank() {
      return at(' ') || at(TAB);
    }
  }
}
