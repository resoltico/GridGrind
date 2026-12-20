package dev.erst.gridgrind.engine.backend.xssf;

import dev.erst.gridgrind.core.problem.WorkbookContentIssue;
import dev.erst.gridgrind.core.problem.WorkbookContentLocation;
import dev.erst.gridgrind.core.vocabulary.CellAddress;
import java.io.IOException;
import java.nio.file.Path;
import java.util.Collections;
import java.util.IdentityHashMap;
import java.util.Optional;
import java.util.Set;
import org.apache.poi.ooxml.POIXMLException;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.openxml4j.opc.PackageRelationshipCollection.StoredRelationshipException;
import org.apache.poi.openxml4j.opc.internal.ContentTypeManager.StoredContentTypeException;
import org.apache.poi.util.RecordFormatException;
import org.apache.poi.xssf.usermodel.XSSFSheet.InvalidHyperlinkBindingException;
import org.apache.poi.xssf.usermodel.XSSFSheet.InvalidStoredCoordinateException;
import org.apache.poi.xssf.usermodel.XSSFSheet.MalformedFormulaDeclarationException;
import org.apache.poi.xssf.usermodel.XSSFWorkbook.InvalidSheetBindingException;
import org.apache.poi.xssf.usermodel.XSSFWorkbook.WorkbookRootBindingException;
import org.apache.xmlbeans.XmlException;
import org.xml.sax.SAXParseException;

/** Classifies only qualified XML failures at an actual workbook source-load boundary. */
public final class WorkbookSourceXmlRefusals {
  private WorkbookSourceXmlRefusals() {}

  /** Opens a package for security processing and retains typed relationship provenance. */
  public static OPCPackage openPackage(Path path, PackageAccess access)
      throws InvalidFormatException {
    try {
      return OPCPackage.open(path.toFile(), access);
    } catch (StoredContentTypeException invalid) {
      throw contentTypeRefusal(invalid, invalid);
    } catch (StoredRelationshipException invalid) {
      throw relationshipRefusal(invalid, invalid);
    }
  }

  /**
   * Preserves source I/O and known XML refusals while keeping unknown provider failures internal.
   * The caller must invoke this only for native source loading, not arbitrary execution failures.
   */
  public static RuntimeException translate(Exception failure) throws IOException {
    if (failure instanceof WorkbookContentRefusalException refusal) return refusal;
    if (failure instanceof UnexpectedNativeContentException unexpected) return unexpected;
    Throwable terminal = qualifiedTerminal(failure);
    if (terminal instanceof Error fatal) throw fatal;
    if (terminal instanceof StoredContentTypeException invalid) {
      return contentTypeRefusal(invalid, failure);
    }
    if (terminal instanceof StoredRelationshipException invalid) {
      return relationshipRefusal(invalid, failure);
    }
    if (terminal instanceof WorkbookRootBindingException invalid) {
      return workbookRootRefusal(invalid, failure);
    }
    if (terminal instanceof InvalidHyperlinkBindingException invalid) {
      return hyperlinkBindingRefusal(invalid, failure);
    }
    if (terminal instanceof InvalidSheetBindingException invalid) {
      return sheetBindingRefusal(invalid, failure);
    }
    if (terminal instanceof InvalidStoredCoordinateException invalid) {
      return worksheetCoordinateRefusal(invalid, failure);
    }
    if (terminal instanceof MalformedFormulaDeclarationException malformed) {
      return formulaDeclarationRefusal(malformed, failure);
    }
    if (terminal instanceof RecordFormatException) {
      return packageRefusal(WorkbookContentIssue.PACKAGE_SIZE_LIMIT, failure);
    }
    if (terminal instanceof IOException io) {
      if (io.getMessage() != null && io.getMessage().contains("Zip bomb detected!")) {
        return packageRefusal(WorkbookContentIssue.PACKAGE_SIZE_LIMIT, failure);
      }
      throw io;
    }
    if (terminal instanceof POIXMLException xml
        && xml.getMessage() != null
        && xml.getMessage().contains("core document")
        && xml.getMessage().contains("not found")) {
      return packageRefusal(WorkbookContentIssue.PACKAGE_NOT_OPENABLE, failure);
    }
    if (terminal instanceof SAXParseException parse) {
      if (parse.getCause() instanceof Error fatal) throw fatal;
      if (parse.getCause() instanceof IOException io) throw io;
      if (parse.getCause() == null) {
        Optional<Integer> line = positive(parse.getLineNumber());
        Optional<Integer> column = positive(parse.getColumnNumber());
        Optional<WorkbookContentLocation> location =
            line.isPresent() || column.isPresent()
                ? Optional.of(
                    new WorkbookContentLocation(
                        Optional.empty(), Optional.empty(), Optional.empty(), line, column))
                : Optional.empty();
        return new WorkbookContentRefusalException(
            WorkbookContentIssue.XML_SOURCE_REFUSED, location, failure);
      }
    }
    return new UnexpectedNativeContentException(failure);
  }

  static WorkbookContentRefusalException worksheetCoordinateRefusal(
      InvalidStoredCoordinateException invalid, Exception failure) {
    var issue =
        switch (invalid.getKind()) {
          case INVALID_WORKSHEET_ROOT -> WorkbookContentIssue.INVALID_WORKSHEET_ROOT;
          case INVALID_SHEET_DATA -> WorkbookContentIssue.INVALID_WORKSHEET_DATA;
          case INVALID_ROW -> WorkbookContentIssue.INVALID_WORKSHEET_ROW;
          case DUPLICATE_ROW -> WorkbookContentIssue.DUPLICATE_WORKSHEET_ROW;
          case INVALID_CELL -> WorkbookContentIssue.INVALID_WORKSHEET_CELL;
          case DUPLICATE_CELL -> WorkbookContentIssue.DUPLICATE_WORKSHEET_CELL;
          case ROW_MISMATCH -> WorkbookContentIssue.WORKSHEET_CELL_ROW_MISMATCH;
        };
    int row = invalid.getRowNumber();
    String cell = invalid.getCellAddress();
    String rowField = row == 0 ? "worksheet.row" : "worksheet.row[" + row + "]";
    String field =
        switch (invalid.getKind()) {
          case INVALID_WORKSHEET_ROOT -> "worksheet";
          case INVALID_SHEET_DATA -> "worksheet.sheetData";
          case INVALID_ROW, DUPLICATE_ROW -> rowField + ".r";
          case INVALID_CELL -> rowField + ".cell.r";
          case DUPLICATE_CELL, ROW_MISMATCH -> rowField + ".cell[" + cell + "].r";
        };
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.ofNullable(invalid.getPartName()),
                Optional.of(field),
                Optional.empty(),
                Optional.empty())),
        failure);
  }

  static WorkbookContentRefusalException workbookRootRefusal(
      WorkbookRootBindingException invalid, Exception failure) {
    var issue =
        switch (invalid.getKind()) {
          case MISSING -> WorkbookContentIssue.MISSING_WORKBOOK_ROOT;
          case AMBIGUOUS -> WorkbookContentIssue.AMBIGUOUS_WORKBOOK_ROOT;
          case INVALID_TARGET -> WorkbookContentIssue.INVALID_WORKBOOK_ROOT_TARGET;
          case INVALID_TYPE, INVALID_XML_ROOT -> WorkbookContentIssue.INVALID_WORKBOOK_ROOT_PART;
          case UNSUPPORTED_TYPE -> WorkbookContentIssue.UNSUPPORTED_WORKBOOK_ROOT_TYPE;
        };
    String field =
        switch (invalid.getKind()) {
          case MISSING, AMBIGUOUS -> "relationships.officeDocument";
          case INVALID_TARGET -> "relationships.officeDocument.Target";
          case INVALID_TYPE, UNSUPPORTED_TYPE -> "relationships.officeDocument.Type";
          case INVALID_XML_ROOT -> "workbook";
        };
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.of(invalid.getPartName()),
                Optional.of(field),
                Optional.empty(),
                Optional.empty())),
        failure);
  }

  static WorkbookContentRefusalException hyperlinkBindingRefusal(
      InvalidHyperlinkBindingException invalid, Exception failure) {
    return new WorkbookContentRefusalException(
        WorkbookContentIssue.INVALID_HYPERLINK_RELATIONSHIP,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.of(invalid.getPartName()),
                Optional.of("worksheet.hyperlinks.hyperlink[" + invalid.getPosition() + "].r:id"),
                Optional.empty(),
                Optional.empty())),
        failure);
  }

  static WorkbookContentRefusalException contentTypeRefusal(
      StoredContentTypeException invalid, Exception failure) {
    var issue =
        switch (invalid.getKind()) {
          case INVALID_ROOT -> WorkbookContentIssue.INVALID_CONTENT_TYPES_ROOT;
          case NESTED_DECLARATION -> WorkbookContentIssue.NESTED_CONTENT_TYPE_DECLARATION;
          case DUPLICATE_DECLARATION -> WorkbookContentIssue.DUPLICATE_CONTENT_TYPE_DECLARATION;
          case INVALID_DECLARATION -> WorkbookContentIssue.INVALID_CONTENT_TYPE_DECLARATION;
        };
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.of("/[Content_Types].xml"),
                Optional.of(invalid.getField()),
                Optional.empty(),
                Optional.empty())),
        failure);
  }

  static WorkbookContentRefusalException relationshipRefusal(
      StoredRelationshipException invalid, Exception failure) {
    var issue =
        switch (invalid.getKind()) {
          case INVALID_ROOT -> WorkbookContentIssue.INVALID_PACKAGE_RELATIONSHIP_ROOT;
          case NESTED_ENTRY -> WorkbookContentIssue.NESTED_PACKAGE_RELATIONSHIP;
          case DUPLICATE_ID -> WorkbookContentIssue.DUPLICATE_PACKAGE_RELATIONSHIP_ID;
          case INVALID_TARGET -> WorkbookContentIssue.INVALID_PACKAGE_RELATIONSHIP_TARGET;
          case INVALID_MODE -> WorkbookContentIssue.INVALID_PACKAGE_RELATIONSHIP_MODE;
        };
    String entry = "relationships.relationship[" + invalid.getPosition() + "]";
    String field =
        switch (invalid.getKind()) {
          case INVALID_ROOT -> "relationships";
          case NESTED_ENTRY -> entry;
          case DUPLICATE_ID -> entry + ".Id";
          case INVALID_TARGET -> entry + ".Target";
          case INVALID_MODE -> entry + ".TargetMode";
        };
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.of(invalid.getPartName()),
                Optional.of(field),
                Optional.empty(),
                Optional.empty())),
        failure);
  }

  /** Locates the stored workbook entry whose identity or part binding was refused. */
  static WorkbookContentRefusalException sheetBindingRefusal(
      InvalidSheetBindingException invalid, Exception failure) {
    var issue =
        switch (invalid.getKind()) {
          case INVALID_SHEET_LIST -> WorkbookContentIssue.INVALID_WORKBOOK_SHEET_LIST;
          case INVALID_NAME -> WorkbookContentIssue.INVALID_WORKBOOK_SHEET_NAME;
          case INVALID_ID -> WorkbookContentIssue.INVALID_WORKBOOK_SHEET_ID;
          case DUPLICATE_ID -> WorkbookContentIssue.DUPLICATE_WORKBOOK_SHEET_ID;
          case INVALID_RELATIONSHIP -> WorkbookContentIssue.INVALID_WORKBOOK_SHEET_RELATIONSHIP;
          case INVALID_RELATIONSHIP_ROLE -> WorkbookContentIssue.INVALID_WORKBOOK_SHEET_ROLE;
          case SHARED_RELATIONSHIP -> WorkbookContentIssue.SHARED_WORKBOOK_SHEET_RELATIONSHIP;
          case SHARED_PART -> WorkbookContentIssue.SHARED_WORKBOOK_SHEET_PART;
          case UNSUPPORTED_PART -> WorkbookContentIssue.UNSUPPORTED_WORKBOOK_SHEET_PART;
        };
    String field =
        switch (invalid.getKind()) {
          case INVALID_SHEET_LIST -> "workbook.sheets";
          case INVALID_NAME -> "name";
          case INVALID_ID, DUPLICATE_ID -> "sheetId";
          case INVALID_RELATIONSHIP, SHARED_RELATIONSHIP, SHARED_PART, UNSUPPORTED_PART -> "r:id";
          case INVALID_RELATIONSHIP_ROLE -> "r:id.type";
        };
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.of(invalid.getPartName()),
                Optional.of(
                    invalid.getPosition() == 0
                        ? field
                        : "workbook.sheets.sheet[" + invalid.getPosition() + "]." + field),
                Optional.empty(),
                Optional.empty())),
        failure);
  }

  /** Translates a declaration fault proved by the native worksheet reader. */
  static WorkbookContentRefusalException formulaDeclarationRefusal(
      MalformedFormulaDeclarationException malformed, Exception failure) {
    String owner = formulaRangeOwner(malformed.getCellReference());
    String fieldSuffix =
        switch (malformed.getField()) {
          case ARRAY_RANGE -> ".arrayFormula.ref";
          case SHARED_RANGE -> ".sharedFormula.ref";
          case SHARED_INDEX -> ".sharedFormula.si";
        };
    var issue =
        malformed.getField() == MalformedFormulaDeclarationException.Field.SHARED_INDEX
            ? WorkbookContentIssue.SHARED_FORMULA_INDEX
            : WorkbookContentIssue.MALFORMED_FORMULA_RANGE;
    return new WorkbookContentRefusalException(
        issue,
        Optional.of(
            new WorkbookContentLocation(
                Optional.empty(),
                Optional.ofNullable(malformed.getPartName()),
                Optional.of("worksheet" + owner + fieldSuffix),
                Optional.empty(),
                Optional.empty())),
        failure);
  }

  private static String formulaRangeOwner(@org.jspecify.annotations.Nullable String reference) {
    if (reference == null) return "";
    try {
      return ".cell[" + new CellAddress(reference).value() + "]";
    } catch (IllegalArgumentException invalidAddress) {
      return "";
    }
  }

  private static WorkbookContentRefusalException packageRefusal(
      WorkbookContentIssue issue, Exception failure) {
    return new WorkbookContentRefusalException(issue, Optional.empty(), failure);
  }

  private static Throwable qualifiedTerminal(Exception failure) {
    Set<Throwable> seen = Collections.newSetFromMap(new IdentityHashMap<>());
    Throwable current = failure;
    while (current instanceof POIXMLException || current instanceof XmlException) {
      if (!seen.add(current) || current.getCause() == null) return current;
      current = current.getCause();
    }
    return current;
  }

  private static Optional<Integer> positive(int value) {
    return value > 0 ? Optional.of(value) : Optional.empty();
  }
}
