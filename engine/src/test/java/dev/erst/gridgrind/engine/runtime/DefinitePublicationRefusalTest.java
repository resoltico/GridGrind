package dev.erst.gridgrind.engine.runtime;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.nio.file.AccessDeniedException;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.FileSystemException;
import java.nio.file.Path;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;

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
  void recognizesTypedPosixRenameRefusals() {
    Path destination = Path.of("dest");
    assertFalse(
        assertInstanceOf(
                DestinationPublicationRefusedException.class,
                RequestPathPublication.classifyRenameFailure(
                    destination, new AccessDeniedException("dest")))
            .collision());
    assertTrue(
        assertInstanceOf(
                DestinationPublicationRefusedException.class,
                RequestPathPublication.classifyRenameFailure(
                    destination, new FileAlreadyExistsException("dest")))
            .collision());
  }

  @ParameterizedTest
  @ValueSource(
      strings = {
        "Operation not permitted",
        "Device or resource busy",
        "File exists",
        "Input/output error"
      })
  void leavesTextOnlyPosixFailuresUncertain(String reason) {
    var failure = new FileSystemException("source", "dest", reason);
    assertSame(failure, RequestPathPublication.classifyRenameFailure(Path.of("dest"), failure));
  }
}
