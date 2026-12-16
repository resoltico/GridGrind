package dev.erst.gridgrind.tooling;

import dev.erst.gridgrind.core.discovery.ShippedExamples;
import dev.erst.gridgrind.json.codec.GridGrindJsonOutput;
import java.io.IOException;
import java.nio.ByteBuffer;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;

/** Writes the named example requests from the core's shipped examples. */
public final class ExampleRequestFixturesWriter {
  private ExampleRequestFixturesWriter() {}

  /** Writes the example requests for the supplied repository. */
  public static void main(String[] args) throws IOException {
    if (args.length != 2 || !"--write".equals(args[1])) {
      throw new IllegalArgumentException("ExampleRequestFixturesWriter <repository> --write");
    }
    checkOrWrite(Path.of(args[0]), false);
  }

  static void checkOrWrite(Path root, boolean verify) throws IOException {
    Path examples = root.resolve("examples");
    for (var example : ShippedExamples.repositoryExamples()) {
      Path file = examples.resolve(example.requestFileName());
      String expected =
          StandardCharsets.UTF_8
                  .decode(ByteBuffer.wrap(GridGrindJsonOutput.writeRequestBytes(example.plan())))
                  .toString()
              + "\n";
      if (Files.isSymbolicLink(file))
        throw new IOException("Example path is a symbolic link: " + file);
      if (verify) {
        if (!Files.readString(file).equals(expected))
          throw new IOException("Generated example differs: " + file);
      } else {
        Files.writeString(file, expected);
      }
    }
  }
}
