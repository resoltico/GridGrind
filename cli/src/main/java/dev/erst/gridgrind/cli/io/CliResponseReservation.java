package dev.erst.gridgrind.cli.io;

import dev.erst.gridgrind.core.problem.ResponseReservationFailure;
import java.io.IOException;
import java.nio.ByteBuffer;
import java.nio.channels.FileChannel;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.Files;
import java.nio.file.LinkOption;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.util.Objects;

/** One create-new response destination held from execution start through payload delivery. */
public final class CliResponseReservation implements AutoCloseable {
  private final Path responsePath;
  private final FileChannel channel;

  CliResponseReservation(Path responsePath, FileChannel channel) {
    this.responsePath = Objects.requireNonNull(responsePath, "responsePath must not be null");
    this.channel = Objects.requireNonNull(channel, "channel must not be null");
  }

  /** Exclusively creates the response file before workbook execution begins. */
  public static CliResponseReservation reserve(Path requestedPath)
      throws ResponseReservationException {
    Path target = CliResponseWriter.responseTargetPath(requestedPath);
    try {
      FileChannel channel =
          FileChannel.open(
              target,
              StandardOpenOption.CREATE_NEW,
              StandardOpenOption.WRITE,
              LinkOption.NOFOLLOW_LINKS);
      return new CliResponseReservation(target, channel);
    } catch (IOException exception) {
      throw new ResponseReservationException(
          reservationFailureReason(target, exception), target, exception);
    }
  }

  private static ResponseReservationFailure reservationFailureReason(
      Path target, IOException failure) {
    if (Files.isDirectory(target, LinkOption.NOFOLLOW_LINKS)) {
      return ResponseReservationFailure.DIRECTORY;
    }
    return failure instanceof FileAlreadyExistsException
        ? ResponseReservationFailure.EXISTS
        : ResponseReservationFailure.UNWRITABLE;
  }

  /** Writes and forces the response through the already-reserved descriptor. */
  public void write(byte[] payload) throws IOException {
    Objects.requireNonNull(payload, "payload must not be null");
    ByteBuffer buffer = ByteBuffer.wrap(payload);
    while (buffer.hasRemaining()) {
      channel.write(buffer);
    }
    channel.force(true);
  }

  public Path responsePath() {
    return responsePath;
  }

  @Override
  public void close() throws IOException {
    channel.close();
  }

  /** Checked refusal before any workbook execution can start. */
  public static final class ResponseReservationException extends IOException {
    private static final long serialVersionUID = 1L;

    private final ResponseReservationFailure reason;

    ResponseReservationException(
        ResponseReservationFailure reason, Path responsePath, IOException cause) {
      super(reason.message(responsePath.toString()), cause);
      this.reason = reason;
    }

    public ResponseReservationFailure reason() {
      return reason;
    }
  }
}
