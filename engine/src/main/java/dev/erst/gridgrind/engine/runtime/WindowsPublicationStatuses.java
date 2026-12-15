package dev.erst.gridgrind.engine.runtime;

/** NT rename statuses that establish the rename did not occur. */
final class WindowsPublicationStatuses {
  private WindowsPublicationStatuses() {}

  static boolean definiteRenameStatus(int status) {
    return status == 0xc0000022
        || status == 0xc0000043
        || status == 0xc0000121
        || status == 0xc0000035;
  }
}
