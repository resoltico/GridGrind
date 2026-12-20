package dev.erst.gridgrind.engine.layout;

import java.util.HashSet;
import java.util.Set;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.opc.PackageRelationship;
import org.apache.poi.openxml4j.opc.TargetMode;
import org.apache.poi.xssf.model.ExternalLinksTable;
import org.apache.poi.xssf.usermodel.XSSFRelation;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/** Verifies the package edges for workbook-external references preserved by sheet copy. */
final class SheetCopyExternalLinks {
  private static final String LINK = XSSFRelation.EXTERNAL_LINKS.getRelation();
  private static final String LINK_PATH =
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

  private SheetCopyExternalLinks() {}

  static Set<PackageRelationship> preservedEdges(XSSFWorkbook workbook)
      throws InvalidFormatException {
    var references = workbook.getCTWorkbook().getExternalReferences();
    if (references == null) return Set.of();

    var links = workbook.getExternalLinksTables();
    var ordered = references.getExternalReferenceList();
    if (links == null || links.size() != ordered.size()) throw unsupported();

    var edges = new HashSet<PackageRelationship>();
    var workbookPart = workbook.getPackagePart();
    for (int index = 0; index < ordered.size(); index++) {
      var link = links.get(index);
      var edge = workbookPart.getRelationship(ordered.get(index).getId());
      if (edge == null
          || edge.getTargetMode() != TargetMode.INTERNAL
          || !LINK.equals(edge.getRelationshipType())
          || !workbookPart.getRelatedPart(edge).equals(link.getPackagePart())
          || !XSSFRelation.EXTERNAL_LINKS
              .getContentType()
              .equals(link.getPackagePart().getContentType())) {
        throw unsupported();
      }
      if (!edges.add(edge) || !edges.add(externalBookPath(link))) throw unsupported();
    }
    return Set.copyOf(edges);
  }

  private static PackageRelationship externalBookPath(ExternalLinksTable link) {
    var xml = link.getCTExternalLink();
    if (!xml.isSetExternalBook() || xml.isSetDdeLink() || xml.isSetOleLink()) throw unsupported();
    var edge = link.getPackagePart().getRelationship(xml.getExternalBook().getId());
    if (edge == null
        || edge.getTargetMode() != TargetMode.EXTERNAL
        || !LINK_PATH.equals(edge.getRelationshipType())
        || !edge.getTargetURI().isAbsolute()) {
      throw unsupported();
    }
    return edge;
  }

  private static IllegalArgumentException unsupported() {
    return new IllegalArgumentException(
        "COPY_SHEET cannot establish the target of an external workbook link.");
  }
}
