package dev.erst.gridgrind.engine.runtime;

import java.nio.charset.StandardCharsets;
import java.security.MessageDigest;
import java.security.NoSuchAlgorithmException;
import java.util.HexFormat;

/** Names a sibling lock without exceeding an NTFS or POSIX leaf limit. */
final class DestinationWriterLockName {
  private DestinationWriterLockName() {}

  static String forLeaf(String leaf) {
    String literal = "." + leaf + ".gridgrind-lock";
    if (literal.length() <= 255 && literal.getBytes(StandardCharsets.UTF_8).length <= 255) {
      return literal;
    }
    try {
      byte[] digest =
          MessageDigest.getInstance("SHA-256").digest(leaf.getBytes(StandardCharsets.UTF_8));
      return ".gridgrind-lock-" + HexFormat.of().formatHex(digest);
    } catch (NoSuchAlgorithmException impossible) {
      throw new AssertionError("SHA-256 is required by the Java runtime", impossible);
    }
  }
}
