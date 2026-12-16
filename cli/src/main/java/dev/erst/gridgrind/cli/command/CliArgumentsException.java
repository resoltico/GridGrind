package dev.erst.gridgrind.cli.command;

import java.nio.file.Path;
import java.util.Objects;
import java.util.Optional;
import org.jspecify.annotations.Nullable;

/** Signals an unrecognized or malformed CLI argument. */
final class CliArgumentsException extends IllegalArgumentException {
  private static final long serialVersionUID = 1L;

  private final String argument;
  private final ArgumentFailure failure;
  private transient @Nullable Path responsePath;

  CliArgumentsException(String argument, String message) {
    this(argument, message, ArgumentFailure.USAGE);
  }

  CliArgumentsException(String argument, String message, Throwable cause) {
    this(argument, message, ArgumentFailure.USAGE, cause);
  }

  CliArgumentsException(String argument, String message, ArgumentFailure failure) {
    this(argument, message, failure, null);
  }

  CliArgumentsException(
      String argument, String message, ArgumentFailure failure, @Nullable Throwable cause) {
    super(message, cause);
    this.argument = Objects.requireNonNull(argument, "argument must not be null");
    this.failure = Objects.requireNonNull(failure, "failure must not be null");
  }

  static CliArgumentsException unsupportedOption(String argument, String command) {
    return new CliArgumentsException(
        argument, command + " does not allow " + argument, ArgumentFailure.UNSUPPORTED_OPTION);
  }

  void setResponsePath(Optional<Path> responsePath) {
    this.responsePath = responsePath.orElse(null);
  }

  Optional<Path> responsePath() {
    return Optional.ofNullable(responsePath);
  }

  ArgumentFailure failure() {
    return failure;
  }

  String argument() {
    return argument;
  }
}
