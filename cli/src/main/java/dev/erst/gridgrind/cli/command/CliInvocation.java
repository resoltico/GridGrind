package dev.erst.gridgrind.cli.command;

import java.nio.file.Path;
import java.util.Objects;
import java.util.Optional;

/** Parsed CLI invocation including the primary command and global render options. */
record CliInvocation(
    CliCommand command,
    Optional<Path> responsePath,
    Optional<CliOutputFormat> outputFormat,
    boolean prettyJson) {
  Optional<Path> earlyResponsePath() {
    return switch (command) {
      case CliCommand.Run _, CliCommand.Doctor _ -> Optional.empty();
      case CliCommand.TemplateGrant grant when grant.forRequestPath().isPresent() ->
          Optional.empty();
      default -> responsePath;
    };
  }

  CliInvocation {
    Objects.requireNonNull(command, "command must not be null");
    Objects.requireNonNull(responsePath, "responsePath must not be null");
    Objects.requireNonNull(outputFormat, "outputFormat must not be null");
  }
}
