package dev.erst.gridgrind.core.vocabulary;

import java.util.Locale;
import java.util.regex.Pattern;

/** The reserved Windows device-name contract shared by filesystem adapters. */
public final class WindowsDeviceNames {
  private static final Pattern LEGACY_DEVICE =
      Pattern.compile("CON|PRN|AUX|NUL|(?:COM|LPT)[1-9¹²³]");
  private static final Pattern TRAILING_SPACES_AND_DOTS = Pattern.compile("[ .]+$");

  private WindowsDeviceNames() {}

  /** Checks one component using Windows device basename and console-name rules. */
  public static boolean isReserved(String component) {
    String name = component.split(":", 2)[0].toUpperCase(Locale.ROOT);
    String trimmed = TRAILING_SPACES_AND_DOTS.matcher(name).replaceFirst("");
    if ("CONIN$".equals(trimmed) || "CONOUT$".equals(trimmed)) {
      return true;
    }
    // Console device names match the whole name. Legacy DOS devices ignore extensions.
    String stem = trimmed.split("\\.", 2)[0].stripTrailing();
    return LEGACY_DEVICE.matcher(stem).matches();
  }
}
