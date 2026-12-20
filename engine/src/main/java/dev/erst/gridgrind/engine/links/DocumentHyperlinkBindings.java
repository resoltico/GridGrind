package dev.erst.gridgrind.engine.links;

import dev.erst.gridgrind.core.vocabulary.ProtocolDefinedNameValidation;
import dev.erst.gridgrind.engine.backend.xssf.SheetCollectionAdapter;
import dev.erst.gridgrind.engine.names.NamedRangeAdapter;
import java.util.Optional;
import org.apache.poi.ss.usermodel.Name;
import org.apache.poi.xssf.usermodel.XSSFSheet;

/** Resolves defined names in document hyperlink locations. */
public final class DocumentHyperlinkBindings {
  private DocumentHyperlinkBindings() {}

  /** Resolves a local name, a workbook name or an explicitly qualified worksheet name. */
  public static Optional<Name> definedName(XSSFSheet owner, String location) {
    String target = location.startsWith("#") ? location.substring(1) : location;
    var workbook = owner.getWorkbook();
    return NamedRangeAdapter.resolveReference(workbook, workbook.getSheetIndex(owner), target);
  }

  /** Resolves a table navigation target when a defined name does not own it. */
  public static Optional<org.apache.poi.xssf.usermodel.XSSFTable> table(
      XSSFSheet owner, String location) {
    if (definedName(owner, location).isPresent()) return Optional.empty();
    String target = location.startsWith("#") ? location.substring(1) : location;
    int bang = target.lastIndexOf('!');
    String name = target.substring(bang + 1);
    if (!ProtocolDefinedNameValidation.hasIdentifierSyntax(name)) return Optional.empty();
    String scope = bang < 0 ? null : unquoteSheet(target.substring(0, bang));
    if (scope == null) {
      return dev.erst.gridgrind.engine.tables.TableAdapter.resolveNativeTable(
          owner.getWorkbook(), name, null);
    }
    return SheetCollectionAdapter.findSheet(owner.getWorkbook(), scope)
        .flatMap(sheet ->
            dev.erst.gridgrind.engine.tables.TableAdapter.resolveNativeTable(
                owner.getWorkbook(), name, sheet.getSheetName()));
  }

  /** Decodes a worksheet qualifier's doubled apostrophes. */
  public static String unquoteSheet(String qualifier) {
    return qualifier.length() > 1 && qualifier.startsWith("'") && qualifier.endsWith("'")
        ? qualifier.substring(1, qualifier.length() - 1).replace("''", "'")
        : qualifier;
  }
}
