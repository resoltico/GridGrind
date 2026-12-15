package dev.erst.gridgrind.engine.backend.xssf;

import dev.erst.gridgrind.core.limits.Limit;
import dev.erst.gridgrind.core.model.formula.ResolvedFormulaEnvironment;
import dev.erst.gridgrind.core.model.security.OoxmlPackageSecurityReport;
import dev.erst.gridgrind.core.model.security.ResolvedOpenSecurity;
import dev.erst.gridgrind.engine.formulas.FormulaRuntime;
import dev.erst.gridgrind.engine.security.SecurityAdapter;
import java.io.IOException;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Objects;
import java.util.Optional;
import org.apache.poi.openxml4j.exceptions.NotOfficeXmlFileException;
import org.apache.poi.openxml4j.util.ZipSecureFile;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/** Factory and open surface for materializing workbook wrappers. */
@dev.erst.gridgrind.core.limits.EnforcesLimit({
  dev.erst.gridgrind.core.limits.Limit.ID_WORKBOOK_SOURCE_CONTENT_FORMAT,
  dev.erst.gridgrind.core.limits.Limit.ID_ZIP_DECOMPRESSION_LIMITS
})
public final class XssfWorkbooks {
  private XssfWorkbooks() {}

  /** Creates an empty XLSX workbook. */
  public static XssfWorkbook create() {
    return new XssfWorkbook(new XSSFWorkbook());
  }

  /** Wraps one already-materialized POI workbook inside the GridGrind workbook boundary. */
  public static XssfWorkbook wrap(XSSFWorkbook workbook) {
    Objects.requireNonNull(workbook, "workbook must not be null");
    return new XssfWorkbook(workbook);
  }

  /** Creates an empty XLSX workbook with the supplied formula-evaluation environment. */
  public static XssfWorkbook create(ResolvedFormulaEnvironment formulaEnvironment)
      throws IOException {
    return new XssfWorkbook(new XSSFWorkbook(), formulaEnvironment);
  }

  /** Opens an existing workbook file from disk with explicit temp-file ownership. */
  public static XssfWorkbook open(Path workbookPath, WorkbookTempFileFactory tempFileFactory)
      throws IOException {
    return open(workbookPath, new ResolvedOpenSecurity.Unencrypted(), tempFileFactory);
  }

  /**
   * Opens an existing workbook with explicit package-open settings and a custom temp-file factory.
   */
  public static XssfWorkbook open(
      Path workbookPath, ResolvedOpenSecurity openOptions, WorkbookTempFileFactory tempFileFactory)
      throws IOException {
    return SecurityAdapter.openWorkbook(workbookPath, openOptions, tempFileFactory);
  }

  /** Opens an existing workbook file from disk with formula evaluation and temp ownership. */
  public static XssfWorkbook open(
      Path workbookPath,
      ResolvedFormulaEnvironment formulaEnvironment,
      WorkbookTempFileFactory tempFileFactory)
      throws IOException {
    return open(
        workbookPath, formulaEnvironment, new ResolvedOpenSecurity.Unencrypted(), tempFileFactory);
  }

  /**
   * Opens an existing workbook with formula and package-open settings plus a custom temp-file
   * factory.
   */
  public static XssfWorkbook open(
      Path workbookPath,
      ResolvedFormulaEnvironment formulaEnvironment,
      ResolvedOpenSecurity openOptions,
      WorkbookTempFileFactory tempFileFactory)
      throws IOException {
    return SecurityAdapter.openWorkbook(
        workbookPath, formulaEnvironment, openOptions, tempFileFactory);
  }

  // Apply the core-owned ZIP decompression limits before opening native packages.
  static {
    ZipSecureFile.setMinInflateRatio(Limit.MIN_ZIP_INFLATE_RATIO); // 1:100 max decompression ratio
    ZipSecureFile.setMaxEntrySize(Limit.MAX_ZIP_ENTRY_SIZE);
  }

  /** Opens a plain materialized workbook with retained source-security metadata. */
  public static XssfWorkbook openMaterializedWorkbook(
      Path workbookPath,
      Optional<Path> sourcePath,
      OoxmlPackageSecurityReport loadedPackageSecurity,
      Optional<String> sourceEncryptionPassword)
      throws IOException {
    Objects.requireNonNull(workbookPath, "workbookPath must not be null");
    Objects.requireNonNull(loadedPackageSecurity, "loadedPackageSecurity must not be null");

    Path absolutePath = workbookPath.toAbsolutePath();
    if (!Files.exists(absolutePath)) {
      throw new WorkbookNotFoundException(absolutePath);
    }

    try (InputStream inputStream = Files.newInputStream(absolutePath)) {
      try {
        return openMaterializedWorkbook(
            loadNativeWorkbook(inputStream),
            sourcePath,
            loadedPackageSecurity,
            sourceEncryptionPassword);
      } catch (NotOfficeXmlFileException exception) {
        throw new WorkbookNotOpenableException(sourcePath.orElse(absolutePath), exception);
      }
    }
  }

  /** Opens a plain materialized workbook with retained source-security metadata. */
  public static XssfWorkbook openMaterializedWorkbook(
      Path workbookPath,
      ResolvedFormulaEnvironment formulaEnvironment,
      Optional<Path> sourcePath,
      OoxmlPackageSecurityReport loadedPackageSecurity,
      Optional<String> sourceEncryptionPassword)
      throws IOException {
    Objects.requireNonNull(workbookPath, "workbookPath must not be null");
    Objects.requireNonNull(loadedPackageSecurity, "loadedPackageSecurity must not be null");

    Path absolutePath = workbookPath.toAbsolutePath();
    if (!Files.exists(absolutePath)) {
      throw new WorkbookNotFoundException(absolutePath);
    }

    try (InputStream inputStream = Files.newInputStream(absolutePath)) {
      try {
        return openMaterializedWorkbook(
            loadNativeWorkbook(inputStream),
            formulaEnvironment,
            sourcePath,
            loadedPackageSecurity,
            sourceEncryptionPassword);
      } catch (NotOfficeXmlFileException exception) {
        throw new WorkbookNotOpenableException(sourcePath.orElse(absolutePath), exception);
      }
    }
  }

  /** Restricts source-XML classification to native parsing, not formula/runtime initialization. */
  private static XSSFWorkbook loadNativeWorkbook(InputStream inputStream) throws IOException {
    try {
      return new XSSFWorkbook(inputStream);
    } catch (NotOfficeXmlFileException failure) {
      throw failure;
    } catch (IOException | RuntimeException failure) {
      throw WorkbookSourceXmlRefusals.translate(failure);
    }
  }

  static XssfWorkbook openMaterializedWorkbook(
      XSSFWorkbook xssfWorkbook,
      Optional<Path> sourcePath,
      OoxmlPackageSecurityReport loadedPackageSecurity,
      Optional<String> sourceEncryptionPassword)
      throws IOException {
    try {
      return new XssfWorkbook(
          xssfWorkbook,
          FormulaRuntime.poi(xssfWorkbook.getCreationHelper().createFormulaEvaluator()),
          sourcePath,
          loadedPackageSecurity,
          sourceEncryptionPassword);
    } catch (RuntimeException exception) {
      closeWorkbookAfterOpenFailure(xssfWorkbook, exception);
      throw exception;
    }
  }

  static XssfWorkbook openMaterializedWorkbook(
      XSSFWorkbook xssfWorkbook,
      ResolvedFormulaEnvironment formulaEnvironment,
      Optional<Path> sourcePath,
      OoxmlPackageSecurityReport loadedPackageSecurity,
      Optional<String> sourceEncryptionPassword)
      throws IOException {
    try {
      return new XssfWorkbook(
          xssfWorkbook,
          FormulaRuntime.poi(xssfWorkbook, formulaEnvironment),
          sourcePath,
          loadedPackageSecurity,
          sourceEncryptionPassword);
    } catch (IOException | RuntimeException exception) {
      closeWorkbookAfterOpenFailure(xssfWorkbook, exception);
      throw exception;
    }
  }

  static void closeWorkbookAfterOpenFailure(XSSFWorkbook workbook, Exception exception)
      throws IOException {
    try {
      workbook.close();
    } catch (IOException closeException) {
      exception.addSuppressed(closeException);
    }
  }
}
