package dev.erst.gridgrind.cli.command;

import java.util.Arrays;
import java.util.Locale;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** Concrete host command names shared by parsing and pre-execution diagnostics. */
enum CommandName {
  RUN,
  DOCTOR,
  CATALOG,
  SCHEMA,
  RECIPE,
  TEMPLATE,
  HELP("--help", "-h"),
  VERSION("--version", null),
  LICENSE;

  private final @Nullable String longFlag;
  private final @Nullable String shortFlag;

  CommandName() {
    this(null, null);
  }

  CommandName(@Nullable String longFlag, @Nullable String shortFlag) {
    this.longFlag = longFlag;
    this.shortFlag = shortFlag;
  }

  String token() {
    return name().toLowerCase(Locale.ROOT);
  }

  private boolean accepts(@Nullable String token) {
    return token().equals(token)
        || (token != null && (token.equals(longFlag) || token.equals(shortFlag)));
  }

  static Optional<CommandName> forToken(String token) {
    return Arrays.stream(values()).filter(command -> command.accepts(token)).findFirst();
  }

  static boolean isHelpOption(String token) {
    return token.startsWith("-") && HELP.accepts(token);
  }

  CliCommand.HelpTopic helpTopic() {
    return CliCommand.HelpTopic.valueOf(name());
  }

  static String primary(String[] args) {
    return args.length == 0
        ? HELP.token()
        : forToken(args[0]).map(CommandName::token).orElse("cli");
  }
}
