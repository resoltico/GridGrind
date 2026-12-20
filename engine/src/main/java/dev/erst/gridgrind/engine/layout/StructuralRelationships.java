package dev.erst.gridgrind.engine.layout;

import java.util.Objects;
import java.util.Set;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.openxml4j.opc.PackageRelationship;
import org.apache.poi.openxml4j.opc.PackagingURIHelper;
import org.apache.poi.openxml4j.opc.TargetMode;
import org.apache.poi.xssf.usermodel.XSSFRelation;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.jspecify.annotations.Nullable;

/** Accounts for raw OPC edges before a workbook identity or coordinate transform. */
public final class StructuralRelationships {
  private static final String OFFICE =
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  private static final String PACKAGE =
      "http://schemas.openxmlformats.org/package/2006/relationships/";
  private static final String ROOT = "/";
  private static final String WORKBOOK = XSSFRelation.WORKBOOK.getContentType();
  private static final String SHEET = XSSFRelation.WORKSHEET.getContentType();
  private static final String DRAWING = XSSFRelation.DRAWINGS.getContentType();
  private static final String VML = XSSFRelation.VML_DRAWINGS.getContentType();

  private StructuralRelationships() {}

  /** Refuses when an edge's dependency on the edited workbook state cannot be ruled out. */
  @SuppressWarnings("PMD.CloseResource") // The execution owns the workbook and its package.
  public static void requireKnownImpact(XSSFSheet affected, String operation) {
    var workbook = affected.getWorkbook();
    OPCPackage pkg = workbook.getPackage();
    try {
      Set<PackageRelationship> copiedBookLinks =
          "COPY_SHEET".equals(operation)
              ? SheetCopyExternalLinks.preservedEdges(workbook)
              : Set.of();
      checkEdges(pkg, ROOT, ROOT, pkg.getRelationships(), operation, copiedBookLinks);
      for (PackagePart part : pkg.getParts()) {
        if (!part.isRelationshipPart()) {
          checkEdges(
              pkg,
              part.getPartName().getName(),
              part.getContentType(),
              part.getRelationships(),
              operation,
              copiedBookLinks);
        }
      }
    } catch (InvalidFormatException failure) {
      throw new IllegalArgumentException(
          operation + " cannot establish package relationship impact.", failure);
    }
  }

  private static void checkEdges(
      OPCPackage pkg,
      String owner,
      String source,
      Iterable<PackageRelationship> relationships,
      String operation,
      Set<PackageRelationship> copiedBookLinks)
      throws InvalidFormatException {
    for (PackageRelationship edge : relationships) {
      if (!copiedBookLinks.contains(edge) && !knownEdge(pkg, source, edge)) {
        throw new IllegalArgumentException(
            operation
                + " cannot establish the impact of package relationship "
                + edge.getId()
                + " on "
                + owner
                + " ("
                + edge.getRelationshipType()
                + ").");
      }
    }
  }

  private static boolean knownEdge(OPCPackage pkg, String source, PackageRelationship edge)
      throws InvalidFormatException {
    String type = edge.getRelationshipType();
    if (edge.getTargetMode() == TargetMode.EXTERNAL) {
      return (source.equals(SHEET) || source.equals(DRAWING))
          && (OFFICE + "hyperlink").equals(type);
    }
    var uri = PackagingURIHelper.resolvePartUri(edge.getSourceURI(), edge.getTargetURI());
    var part = pkg.getPart(PackagingURIHelper.createPartName(uri));
    // New packages can defer the standard core-properties part until serialization.
    if (ROOT.equals(source)
        && (PACKAGE + "metadata/core-properties").equals(type)
        && part == null) {
      return "/docProps/core.xml".equals(uri.getPath());
    }
    return part != null && knownInternal(source, type, part);
  }

  private static boolean knownInternal(String source, String type, PackagePart part) {
    String target = part.getContentType();
    return switch (type) {
      case OFFICE + "officeDocument" -> ROOT.equals(source) && target.equals(WORKBOOK);
      case PACKAGE + "metadata/core-properties" ->
          ROOT.equals(source)
              && "application/vnd.openxmlformats-package.core-properties+xml".equals(target);
      case OFFICE + "extended-properties" ->
          ROOT.equals(source)
              && "application/vnd.openxmlformats-officedocument.extended-properties+xml"
                  .equals(target);
      case OFFICE + "custom-properties" ->
          ROOT.equals(source)
              && "application/vnd.openxmlformats-officedocument.custom-properties+xml"
                  .equals(target);
      case PACKAGE + "digital-signature/origin" ->
          ROOT.equals(source)
              && "application/vnd.openxmlformats-package.digital-signature-origin".equals(target);
      case PACKAGE + "digital-signature/signature" ->
          "application/vnd.openxmlformats-package.digital-signature-origin".equals(source)
              && "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"
                  .equals(target);
      case OFFICE + "worksheet" -> source.equals(WORKBOOK) && target.equals(SHEET);
      case OFFICE + "sharedStrings" -> from(source, WORKBOOK, target, XSSFRelation.SHARED_STRINGS);
      case OFFICE + "styles" -> from(source, WORKBOOK, target, XSSFRelation.STYLES);
      case OFFICE + "theme" -> from(source, WORKBOOK, target, XSSFRelation.THEME);
      case OFFICE + "drawing" -> source.equals(SHEET) && target.equals(DRAWING);
      case OFFICE + "vmlDrawing" -> source.equals(SHEET) && target.equals(VML);
      case OFFICE + "comments" -> from(source, SHEET, target, XSSFRelation.SHEET_COMMENTS);
      case OFFICE + "table" -> from(source, SHEET, target, XSSFRelation.TABLE);
      case OFFICE + "chart" -> from(source, DRAWING, target, XSSFRelation.CHART);
      case OFFICE + "printerSettings" -> from(source, SHEET, target, XSSFRelation.PRINTER_SETTINGS);
      case OFFICE + "pivotTable" -> from(source, SHEET, target, XSSFRelation.PIVOT_TABLE);
      case OFFICE + "pivotCacheDefinition" ->
          (source.equals(WORKBOOK) || source.equals(XSSFRelation.PIVOT_TABLE.getContentType()))
              && target.equals(XSSFRelation.PIVOT_CACHE_DEFINITION.getContentType());
      case OFFICE + "pivotCacheRecords" ->
          from(
              source,
              XSSFRelation.PIVOT_CACHE_DEFINITION.getContentType(),
              target,
              XSSFRelation.PIVOT_CACHE_RECORDS);
      case OFFICE + "image" ->
          (source.equals(SHEET)
                  || source.equals(DRAWING)
                  || source.equals(VML)
                  || source.equals(WORKBOOK))
              && target.startsWith("image/");
      case OFFICE + "oleObject", OFFICE + "package" ->
          (source.equals(SHEET) || source.equals(DRAWING))
              && part.getPartName().getName().startsWith("/xl/embeddings/");
      default -> false;
    };
  }

  private static boolean from(
      String source, @Nullable String expectedSource, String target, XSSFRelation relation) {
    return source.equals(expectedSource) && Objects.equals(target, relation.getContentType());
  }
}
