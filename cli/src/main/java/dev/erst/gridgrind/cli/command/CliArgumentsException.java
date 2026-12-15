package dev.erst.gridgrind.cli.command;

import java.util.Objects;

/** Signals an unrecognized or malformed CLI argument. */
final class CliArgumentsException extends IllegalArgumentException {
  private static final long serialVersionUID = 1L;

  private final String argument;
  private final boolean unsupportedOption;

  CliArgumentsException(String argument, String message) {
    super(message);
    this.argument = Objects.requireNonNull(argument, "argument must not be null");
    this.unsupportedOption = false;
  }

  CliArgumentsException(String argument, String message, Throwable cause) {
    super(message, cause);
    this.argument = Objects.requireNonNull(argument, "argument must not be null");
    this.unsupportedOption = false;
  }

  private CliArgumentsException(String argument, String message, boolean unsupportedOption) {
    super(message);
    this.argument = Objects.requireNonNull(argument, "argument must not be null");
    this.unsupportedOption = unsupportedOption;
  }

  static CliArgumentsException unsupportedOption(String argument, String command) {
    return new CliArgumentsException(argument, command + " does not allow " + argument, true);
  }

  boolean unsupportedOption() {
    return unsupportedOption;
  }

  String argument() {
    return argument;
  }
}
