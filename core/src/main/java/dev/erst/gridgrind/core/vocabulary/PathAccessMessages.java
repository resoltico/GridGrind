package dev.erst.gridgrind.core.vocabulary;

/** Request path diagnostics shared by host adapters. */
public final class PathAccessMessages {
  private PathAccessMessages() {}

  /** Explains the refusal of an NTFS short name or of a new name with the same shape. */
  public static String windowsShortName(String component) {
    return "Windows path component \"%s\" uses the form of an 8.3 short name. Use the existing"
            .formatted(component)
        + " entry's stored long name or choose a different name for a new entry.";
  }
}
