package dev.erst.gridgrind.testing;

import java.util.List;

/** Expected Windows device-name classifications shared by the path boundary tests. */
public final class WindowsDeviceNameCases {
  private WindowsDeviceNameCases() {}

  /** One path component and its expected classification. */
  public record Component(String name, boolean reserved) {}

  /** Exercises legacy DOS basenames, console devices, and ordinary near matches. */
  private static List<Component> components() {
    return List.of(
        new Component("con.xlsx", true),
        new Component("PRN", true),
        new Component("Aux.backup.xlsx", true),
        new Component("nul", true),
        new Component("COM¹.xlsx", true),
        new Component("lpt9.xlsx", true),
        new Component("CONIN$", true),
        new Component("ConOut$", true),
        new Component("CONIN$.xlsx", false),
        new Component("CONOUT$.json", false),
        new Component("CONOUT$.tar.gz", false),
        new Component("COM0.xlsx", false),
        new Component("console.xlsx", false));
  }

  /** Components that refer to a reserved name. */
  public static List<String> reserved() {
    return components().stream().filter(Component::reserved).map(Component::name).toList();
  }

  /** Components that refer to ordinary entries. */
  public static List<String> ordinary() {
    return components().stream()
        .filter(component -> !component.reserved())
        .map(Component::name)
        .toList();
  }
}
