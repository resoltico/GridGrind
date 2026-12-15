package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.nio.file.AccessDeniedException;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.FileSystemException;
import org.junit.jupiter.api.Test;

/** Checks which primitive failures prove that publication did not occur. */
class DefinitePublicationRefusalTest {
  @Test
  void lockNamesFitTheLeafLimitEvenForLongOrMultibyteDestinations() {
    assertEquals(".book.xlsx.gridgrind-lock", DestinationWriterLockName.forLeaf("book.xlsx"));
    String longName = DestinationWriterLockName.forLeaf("a".repeat(245) + ".xlsx");
    String unicodeName = DestinationWriterLockName.forLeaf("界".repeat(100) + ".xlsx");
    assertTrue(longName.length() <= 255);
    assertTrue(unicodeName.length() <= 255);
    assertNotEquals(longName, unicodeName);
  }

  @Test
  void classifiesNtRenameStatusesWithoutConflatingUnknownErrors() {
    assertTrue(WindowsPublicationStatuses.definiteRenameStatus(0xc0000022));
    assertTrue(WindowsPublicationStatuses.definiteRenameStatus(0xc0000043));
    assertTrue(WindowsPublicationStatuses.definiteRenameStatus(0xc0000121));
    assertTrue(WindowsPublicationStatuses.definiteRenameStatus(0xc0000035));
    assertFalse(WindowsPublicationStatuses.definiteRenameStatus(0xc0000001));
  }

  @Test
  void classifiesKnownPosixRenameErrorsWithoutGuessingOtherFailures() {
    assertTrue(RequestPathPublication.definiteRenameRefusal(new AccessDeniedException("dest")));
    assertTrue(
        RequestPathPublication.definiteRenameRefusal(new FileAlreadyExistsException("dest")));
    assertTrue(
        RequestPathPublication.definiteRenameRefusal(
            new FileSystemException("source", "dest", "Operation not permitted")));
    assertTrue(
        RequestPathPublication.definiteRenameRefusal(
            new FileSystemException("source", "dest", "Device or resource busy")));
    assertFalse(
        RequestPathPublication.definiteRenameRefusal(
            new FileSystemException("source", "dest", "Input/output error")));
  }
}
