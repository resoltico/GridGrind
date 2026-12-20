package dev.erst.gridgrind.core.problem;

/** Closed, safe reasons for native workbook-content refusals. */
public enum WorkbookContentIssue {
  PACKAGE_NOT_OPENABLE(
      GridGrindProblemCode.WORKBOOK_NOT_OPENABLE,
      "Workbook package is missing its core workbook part."),
  MISSING_WORKBOOK_ROOT(
      GridGrindProblemCode.WORKBOOK_NOT_OPENABLE,
      "The package has no root officeDocument relationship."),
  AMBIGUOUS_WORKBOOK_ROOT(
      GridGrindProblemCode.WORKBOOK_NOT_OPENABLE,
      "The package defines more than one root officeDocument relationship."),
  INVALID_WORKBOOK_ROOT_TARGET(
      GridGrindProblemCode.WORKBOOK_NOT_OPENABLE,
      "The package root officeDocument relationship must target an existing internal part."),
  INVALID_WORKBOOK_ROOT_PART(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "The root officeDocument binding must lead to a compatible SpreadsheetML workbook part."),
  UNSUPPORTED_WORKBOOK_ROOT_TYPE(
      GridGrindProblemCode.UNSUPPORTED_WORKBOOK_CONTENT,
      "The package uses an unsupported workbook root relationship or part type."),
  INVALID_HYPERLINK_RELATIONSHIP(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A worksheet hyperlink anchor does not bind to a stored hyperlink relationship."),
  PACKAGE_SIZE_LIMIT(
      GridGrindProblemCode.WORKBOOK_NOT_OPENABLE,
      "Workbook package exceeds a native reader size or ZIP expansion limit."),
  XML_SOURCE_REFUSED(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "Workbook XML is malformed or contains declarations this reader does not accept."),
  INVALID_NATIVE_VALUE(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "Workbook content contains a value outside its native schema."),
  INVALID_WORKSHEET_ROOT(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A worksheet part must have an OOXML worksheet root."),
  INVALID_CONTENT_TYPES_ROOT(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "The content-types manifest must have an OPC Types root."),
  NESTED_CONTENT_TYPE_DECLARATION(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A content-type declaration must be a direct child of the Types root."),
  DUPLICATE_CONTENT_TYPE_DECLARATION(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "The content-types manifest declares the same extension or part more than once."),
  INVALID_CONTENT_TYPE_DECLARATION(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A content-type declaration contains an invalid or missing attribute."),
  INVALID_PACKAGE_RELATIONSHIP_TARGET(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored package relationship must have a valid target URI reference."),
  INVALID_PACKAGE_RELATIONSHIP_MODE(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored relationship target mode must be Internal or External when present."),
  INVALID_PACKAGE_RELATIONSHIP_ROOT(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A package relationship part must have an OPC Relationships root."),
  NESTED_PACKAGE_RELATIONSHIP(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "An OPC relationship must be a direct child of its Relationships root."),
  DUPLICATE_PACKAGE_RELATIONSHIP_ID(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A package relationship part contains a duplicate relationship ID."),
  INVALID_WORKBOOK_SHEET_LIST(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A workbook must contain exactly one sheets section."),
  INVALID_WORKBOOK_SHEET_ROLE(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A workbook sheet relationship has an incompatible role or target part type."),
  INVALID_WORKBOOK_SHEET_NAME(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "Stored workbook sheet names must be nonempty and unique."),
  INVALID_WORKBOOK_SHEET_ID(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored workbook sheet must have a positive unsigned sheet ID."),
  DUPLICATE_WORKBOOK_SHEET_ID(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "More than one workbook sheet entry uses the same sheet ID."),
  INVALID_WORKBOOK_SHEET_RELATIONSHIP(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A workbook sheet entry must point to an existing internal part."),
  SHARED_WORKBOOK_SHEET_RELATIONSHIP(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "More than one workbook sheet entry uses the same relationship."),
  SHARED_WORKBOOK_SHEET_PART(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "More than one workbook sheet entry owns the same package part."),
  UNSUPPORTED_WORKBOOK_SHEET_PART(
      GridGrindProblemCode.UNSUPPORTED_WORKBOOK_CONTENT,
      "The stored sheet part type is unsupported by this reader."),
  INVALID_WORKSHEET_DATA(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A worksheet must contain exactly one sheetData element."),
  INVALID_WORKSHEET_ROW(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored worksheet row has an invalid coordinate."),
  DUPLICATE_WORKSHEET_ROW(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "More than one stored worksheet row uses the same coordinate."),
  INVALID_WORKSHEET_CELL(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored worksheet cell has an invalid coordinate."),
  DUPLICATE_WORKSHEET_CELL(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "More than one stored worksheet cell uses the same coordinate."),
  WORKSHEET_CELL_ROW_MISMATCH(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored worksheet cell address disagrees with its enclosing row."),
  MALFORMED_FORMULA_RANGE(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored array or shared formula declares an invalid range."),
  SHARED_FORMULA_INDEX(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored shared formula has a missing or unsupported group index."),
  SHARED_FORMULA_DUPLICATE_MASTER(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A worksheet shared formula index identifies more than one master."),
  SHARED_FORMULA_MISSING_MASTER(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A worksheet shared formula member has no master for its group index."),
  SHARED_FORMULA_MEMBER(
      GridGrindProblemCode.INVALID_WORKBOOK_CONTENT,
      "A stored shared formula master or follower is inconsistent with its group."),
  UNSUPPORTED_PRESERVATION(
      GridGrindProblemCode.UNSUPPORTED_WORKBOOK_CONTENT,
      "The requested operation cannot preserve this native workbook structure."),
  UNSUPPORTED_DEPENDENCY(
      GridGrindProblemCode.UNSUPPORTED_WORKBOOK_CONTENT,
      "The requested operation cannot preserve a required native relationship.");

  private final GridGrindProblemCode code;
  private final String message;

  WorkbookContentIssue(GridGrindProblemCode code, String message) {
    this.code = code;
    this.message = message;
  }

  /** Returns the core-owned refusal kind. */
  public GridGrindProblemCode problemCode() {
    return code;
  }

  /** Describes how to repair the identified content. */
  public String resolutionFor(String publicMessage, ProblemContext context) {
    return switch (this) {
      case INVALID_WORKSHEET_ROOT ->
          "Repair or recreate the affected worksheet before retrying. Its workbook relationship"
              + " must point to a worksheet part with the OOXML worksheet root.";
      case MISSING_WORKBOOK_ROOT,
          AMBIGUOUS_WORKBOOK_ROOT,
          INVALID_WORKBOOK_ROOT_TARGET,
          INVALID_WORKBOOK_ROOT_PART ->
          "Repair or recreate the package with one root officeDocument relationship to its"
              + " internal workbook part.";
      case UNSUPPORTED_WORKBOOK_ROOT_TYPE ->
          "Save the workbook as a supported SpreadsheetML .xlsx package and retry.";
      case INVALID_HYPERLINK_RELATIONSHIP ->
          "Repair or recreate the affected worksheet hyperlink so its relationship ID names"
              + " an existing hyperlink relationship.";
      case INVALID_CONTENT_TYPES_ROOT,
          NESTED_CONTENT_TYPE_DECLARATION,
          DUPLICATE_CONTENT_TYPE_DECLARATION,
          INVALID_CONTENT_TYPE_DECLARATION ->
          "Repair or recreate the package with one valid content-type mapping per extension"
              + " or part in its OPC Types section.";
      case INVALID_PACKAGE_RELATIONSHIP_TARGET, INVALID_PACKAGE_RELATIONSHIP_MODE ->
          "Repair or recreate the affected package relationship with a valid target and mode.";
      case INVALID_PACKAGE_RELATIONSHIP_ROOT, NESTED_PACKAGE_RELATIONSHIP ->
          "Repair or recreate the package so its relationships belong directly to the OPC"
              + " Relationships element.";
      case DUPLICATE_PACKAGE_RELATIONSHIP_ID ->
          "Repair or recreate the package so each stored relationship part defines each ID once.";
      case INVALID_WORKBOOK_SHEET_LIST ->
          "Repair or recreate the workbook with one sheets section containing its sheet entries."
              + " The section may be empty.";
      case INVALID_WORKBOOK_SHEET_ROLE ->
          "Repair or recreate the workbook so each sheet relationship uses the role and part"
              + " type for that kind of sheet.";
      case INVALID_WORKBOOK_SHEET_NAME,
          INVALID_WORKBOOK_SHEET_ID,
          DUPLICATE_WORKBOOK_SHEET_ID,
          INVALID_WORKBOOK_SHEET_RELATIONSHIP,
          SHARED_WORKBOOK_SHEET_RELATIONSHIP,
          SHARED_WORKBOOK_SHEET_PART ->
          "Repair or recreate the workbook so its sheet entries have distinct names, sheet IDs,"
              + " and internal part bindings.";
      case INVALID_WORKSHEET_DATA ->
          "Repair or recreate the affected worksheet before retrying. It must contain exactly"
              + " one sheet data section.";
      case INVALID_WORKSHEET_ROW,
          DUPLICATE_WORKSHEET_ROW,
          INVALID_WORKSHEET_CELL,
          DUPLICATE_WORKSHEET_CELL,
          WORKSHEET_CELL_ROW_MISMATCH ->
          "Repair or recreate the affected worksheet before retrying. Each row and cell must"
              + " have a unique, valid coordinate, and explicit cell addresses must match their"
              + " enclosing row.";
      case MALFORMED_FORMULA_RANGE ->
          "Repair or recreate the array or shared formula group in the source workbook so it"
              + " declares a valid worksheet range, then retry.";
      case SHARED_FORMULA_INDEX,
          SHARED_FORMULA_DUPLICATE_MASTER,
          SHARED_FORMULA_MISSING_MASTER,
          SHARED_FORMULA_MEMBER ->
          "Repair or recreate the shared formula group in the source workbook. Give each group"
              + " a distinct index on its worksheet, one master, and followers inside its range.";
      default -> code.resolutionFor(publicMessage, context);
    };
  }

  /** Returns safe wording without native payload or exception text. */
  public String message() {
    return message;
  }
}
