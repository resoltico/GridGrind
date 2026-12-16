package dev.erst.gridgrind.core.grant;

import dev.erst.gridgrind.core.model.chart.ChartPlotSpec;
import dev.erst.gridgrind.core.model.chart.ChartSeriesSpec;
import dev.erst.gridgrind.core.model.chart.ChartSpec;
import dev.erst.gridgrind.core.model.chart.ChartTitleSpec;
import dev.erst.gridgrind.core.model.customxml.CustomXmlImportSpec;
import dev.erst.gridgrind.core.model.drawing.CommentSpec;
import dev.erst.gridgrind.core.model.drawing.EmbeddedObjectSpec;
import dev.erst.gridgrind.core.model.drawing.PictureDataSpec;
import dev.erst.gridgrind.core.model.drawing.PictureSpec;
import dev.erst.gridgrind.core.model.drawing.ShapeSpec;
import dev.erst.gridgrind.core.model.drawing.SignatureLineSpec;
import dev.erst.gridgrind.core.model.formula.ArrayFormulaSpec;
import dev.erst.gridgrind.core.model.formula.FormulaEnvironmentSpec;
import dev.erst.gridgrind.core.model.formula.FormulaExternalWorkbookSpec;
import dev.erst.gridgrind.core.model.print.HeaderFooterTextSpec;
import dev.erst.gridgrind.core.model.print.PrintLayoutSpec;
import dev.erst.gridgrind.core.model.protection.WorkbookProtectionSpec;
import dev.erst.gridgrind.core.model.security.OoxmlEncryptionSpec;
import dev.erst.gridgrind.core.model.security.OoxmlOpenSecuritySpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceEncryptionSpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceSecuritySpec;
import dev.erst.gridgrind.core.model.security.OoxmlPersistenceSignatureSpec;
import dev.erst.gridgrind.core.model.security.OoxmlSignatureSpec;
import dev.erst.gridgrind.core.model.style.RichTextRunSpec;
import dev.erst.gridgrind.core.model.table.TableSpec;
import dev.erst.gridgrind.core.model.validation.DataValidationErrorAlertSpec;
import dev.erst.gridgrind.core.model.validation.DataValidationPromptSpec;
import dev.erst.gridgrind.core.model.validation.DataValidationSpec;
import dev.erst.gridgrind.core.model.value.CellGridSpec;
import dev.erst.gridgrind.core.model.value.CellRowSpec;
import dev.erst.gridgrind.core.model.value.CellValueSpec;
import dev.erst.gridgrind.core.plan.CellMutationAction;
import dev.erst.gridgrind.core.plan.DrawingMutationAction;
import dev.erst.gridgrind.core.plan.MutationAction;
import dev.erst.gridgrind.core.plan.MutationStep;
import dev.erst.gridgrind.core.plan.Selector;
import dev.erst.gridgrind.core.plan.StructuredMutationAction;
import dev.erst.gridgrind.core.plan.TableCellSelector;
import dev.erst.gridgrind.core.plan.TableRowSelector;
import dev.erst.gridgrind.core.plan.WorkbookMutationAction;
import dev.erst.gridgrind.core.plan.WorkbookPlan;
import dev.erst.gridgrind.core.plan.WorkbookStep;
import dev.erst.gridgrind.core.problem.RequestBoundFragments;
import dev.erst.gridgrind.core.source.BinarySourceSpec;
import dev.erst.gridgrind.core.source.SecretReference;
import dev.erst.gridgrind.core.source.TextSourceSpec;
import java.util.List;
import java.util.Optional;
import java.util.function.Consumer;
import java.util.function.Predicate;

/** Discovers request inputs from typed authored values without opening or resolving them. */
@SuppressWarnings("PMD.ExcessiveImports") // Traversal covers the input-bearing protocol types.
public final class RequestInputs {
  private static final String SIGNATURE_FILE_FIELD =
      "persistence.security.signature.signature.pkcs12Path";

  private RequestInputs() {}

  /** One occurrence of an external input, located at its authored field. */
  public sealed interface Input permits File, StandardInput, Secret {
    /** Returns the protocol field naming the input. */
    String field();
  }

  /** A request-owned file read. */
  public record File(String path, String field) implements Input {}

  /** A request-owned standard-input read. */
  public record StandardInput(String field) implements Input {}

  /** A host-resolved secret reference. */
  public record Secret(SecretReference reference, String field) implements Input {}

  /** Supplies every declared external input in request order. */
  public static void forEach(WorkbookPlan plan, Consumer<Input> visitor) {
    visit(plan, visitor);
  }

  /** Supplies external inputs in independently bound request branches, at their authored fields. */
  public static void forEach(RequestBoundFragments fragments, Consumer<Input> visitor) {
    visit(fragments, visitor);
  }

  private static void visit(Object authored, Consumer<Input> visitor) {
    matches(
        authored,
        "",
        input -> {
          visitor.accept(input);
          return false;
        });
  }

  /** Checks whether a request, acceptance policy, or authored fragment reads standard input. */
  public static boolean requiresStandardInput(Object authored) {
    return matches(authored, "", StandardInput.class::isInstance);
  }

  /** The signing input used by grant derivation and by package signing. */
  public static File signingFile(OoxmlSignatureSpec signature) {
    return new File(signature.pkcs12Path(), SIGNATURE_FILE_FIELD);
  }

  private static boolean matches(Object value, String field, Predicate<Input> test) {
    return switch (value) {
      case TextSourceSpec.Utf8File file -> test.test(new File(file.path(), member(field, "path")));
      case BinarySourceSpec.File file -> test.test(new File(file.path(), member(field, "path")));
      case TextSourceSpec.Stdin _, BinarySourceSpec.Stdin _ ->
          test.test(new StandardInput(member(field, "type")));
      case SecretReference secret -> test.test(new Secret(secret, field));
      case Optional<?> optional ->
          optional.isPresent() && matches(optional.orElseThrow(), field, test);
      case List<?> list -> collection(list, field, test);
      default -> authored(value, new At(field, test));
    };
  }

  private static boolean collection(List<?> values, String field, Predicate<Input> test) {
    for (int index = 0; index < values.size(); index++) {
      if (matches(values.get(index), field + "[" + index + "]", test)) return true;
    }
    return false;
  }

  private static boolean authored(Object value, At at) {
    return switch (value) {
      case WorkbookPlan plan ->
          at.child("source", plan.source())
              || at.child("formulaEnvironment", plan.formulaEnvironment())
              || at.child("persistence", plan.persistence())
              || at.child("steps", plan.steps());
      case RequestBoundFragments fragments ->
          at.child("source", fragments.source())
              || at.child("formulaEnvironment", fragments.formulaEnvironment())
              || at.child("persistence", fragments.persistence())
              || boundSteps(fragments.steps(), at);
      case WorkbookStep step ->
          at.child("target", step.target())
              || (step instanceof MutationStep mutation && at.child("action", mutation.action()));
      case AcceptancePolicy.RequireAll all -> at.child("requirements", all.requirements());
      case AcceptancePolicy.Requirement.TerminalAssertions terminal ->
          at.child("assertions", terminal.assertions());
      case AcceptancePolicy.Requirement.PreserveInspectionFacts facts ->
          at.child("inspections", facts.inspections());
      case TableCellSelector.ByColumnName cell -> at.child("row", cell.row());
      case TableRowSelector.ByKeyCell row -> at.child("expectedValue", row.expectedValue());
      case Selector _ -> false;
      case MutationAction action -> mutationInputs(action, at);
      default -> workbookInputs(value, at) || valueInputs(value, at);
    };
  }

  private static boolean boundSteps(Optional<List<RequestBoundFragments.Step>> steps, At at) {
    for (var step : steps.orElseGet(List::of)) {
      if (at.child("steps[" + step.index() + "]", step.value())) return true;
    }
    return false;
  }

  private static boolean workbookInputs(Object value, At at) {
    return switch (value) {
      case WorkbookPlan.WorkbookSource.ExistingFile source ->
          at.file("path", source.path()) || at.child("security", source.security());
      case WorkbookPlan.WorkbookPersistence.SaveAs save -> at.child("security", save.security());
      case WorkbookPlan.WorkbookPersistence.Overwrite overwrite ->
          at.child("security", overwrite.security());
      case FormulaEnvironmentSpec environment ->
          at.child("externalWorkbooks", environment.externalWorkbooks());
      case FormulaExternalWorkbookSpec workbook -> at.file("path", workbook.path());
      case OoxmlOpenSecuritySpec security -> at.child("passwordRef", security.passwordRef());
      case OoxmlPersistenceSecuritySpec security ->
          at.child("encryption", security.encryption())
              || at.child("signature", security.signature());
      case OoxmlPersistenceEncryptionSpec.Encrypt encrypt ->
          at.child("encryption", encrypt.encryption());
      case OoxmlEncryptionSpec encryption -> at.child("passwordRef", encryption.passwordRef());
      case OoxmlPersistenceSignatureSpec.Sign sign -> at.child("signature", sign.signature());
      case OoxmlSignatureSpec signature ->
          at.test().test(signingFile(signature))
              || at.child("keystorePasswordRef", signature.keystorePasswordRef())
              || at.child("keyPasswordRef", signature.keyPasswordRef());
      case WorkbookProtectionSpec protection ->
          at.child("workbookPasswordRef", protection.workbookPasswordRef())
              || at.child("revisionsPasswordRef", protection.revisionsPasswordRef());
      default -> false;
    };
  }

  private static boolean mutationInputs(MutationAction action, At at) {
    return switch (action) {
      case CellMutationAction.SetCell cell -> at.child("value", cell.value());
      case CellMutationAction.SetRange range -> at.child("rows", range.rows());
      case CellMutationAction.AppendRow row -> at.child("values", row.values());
      case CellMutationAction.SetArrayFormula formula -> at.child("formula", formula.formula());
      case CellMutationAction.SetComment comment -> at.child("comment", comment.comment());
      case DrawingMutationAction.SetPicture picture -> at.child("picture", picture.picture());
      case DrawingMutationAction.SetSignatureLine line ->
          at.child("signatureLine", line.signatureLine());
      case DrawingMutationAction.SetChart chart -> at.child("chart", chart.chart());
      case DrawingMutationAction.SetShape shape -> at.child("shape", shape.shape());
      case DrawingMutationAction.SetEmbeddedObject embedded ->
          at.child("embeddedObject", embedded.embeddedObject());
      case StructuredMutationAction.SetDataValidation validation ->
          at.child("validation", validation.validation());
      case StructuredMutationAction.SetTable table -> at.child("table", table.table());
      case StructuredMutationAction.ImportCustomXmlMapping xml ->
          at.child("mapping", xml.mapping());
      case WorkbookMutationAction.SetPrintLayout layout ->
          at.child("printLayout", layout.printLayout());
      case WorkbookMutationAction.SetSheetProtection protection ->
          at.child("passwordRef", protection.passwordRef());
      case WorkbookMutationAction.SetWorkbookProtection protection ->
          at.child("protection", protection.protection());
      default -> false;
    };
  }

  private static boolean valueInputs(Object value, At at) {
    return switch (value) {
      case CellGridSpec.Typed grid -> at.child("cells", grid.cells());
      case CellRowSpec.Typed row -> at.child("cells", row.cells());
      case CellValueSpec.Text text -> at.child("value", text.value());
      case CellValueSpec.Formula formula -> at.child("value", formula.value());
      case CellValueSpec.RawFormula formula -> at.child("value", formula.value());
      case CellValueSpec.RichText text -> at.child("runs", text.runs());
      case RichTextRunSpec run -> at.child("text", run.text());
      case CommentSpec comment ->
          at.child("text", comment.text()) || at.child("runs", comment.runs());
      case ArrayFormulaSpec formula -> at.child("source", formula.source());
      case TableSpec table -> at.child("comment", table.comment());
      case CustomXmlImportSpec xml -> at.child("xml", xml.xml());
      case PrintLayoutSpec layout ->
          at.child("header", layout.header()) || at.child("footer", layout.footer());
      case HeaderFooterTextSpec segment ->
          at.child("left", segment.left())
              || at.child("center", segment.center())
              || at.child("right", segment.right());
      case DataValidationSpec validation ->
          at.child("prompt", validation.prompt())
              || at.child("errorAlert", validation.errorAlert());
      case DataValidationPromptSpec prompt ->
          at.child("title", prompt.title()) || at.child("text", prompt.text());
      case DataValidationErrorAlertSpec alert ->
          at.child("title", alert.title()) || at.child("text", alert.text());
      default -> drawingInputs(value, at);
    };
  }

  private static boolean drawingInputs(Object value, At at) {
    return switch (value) {
      case PictureSpec picture ->
          at.child("image", picture.image()) || at.child("description", picture.description());
      case PictureDataSpec picture -> at.child("source", picture.source());
      case SignatureLineSpec line -> at.child("plainSignature", line.plainSignature());
      case EmbeddedObjectSpec embedded ->
          at.child("payload", embedded.payload())
              || at.child("previewImage", embedded.previewImage());
      case ShapeSpec.SimpleShape shape -> at.child("text", shape.text());
      case ChartSpec chart -> at.child("title", chart.title()) || at.child("plots", chart.plots());
      case ChartPlotSpec plot -> at.child("series", series(plot));
      case ChartSeriesSpec series -> at.child("title", series.title());
      case ChartTitleSpec.Text title -> at.child("source", title.source());
      default -> false;
    };
  }

  private static List<ChartSeriesSpec> series(ChartPlotSpec plot) {
    return switch (plot) {
      case ChartPlotSpec.Area area -> area.series();
      case ChartPlotSpec.Area3D area -> area.series();
      case ChartPlotSpec.Bar bar -> bar.series();
      case ChartPlotSpec.Bar3D bar -> bar.series();
      case ChartPlotSpec.Doughnut doughnut -> doughnut.series();
      case ChartPlotSpec.Line line -> line.series();
      case ChartPlotSpec.Line3D line -> line.series();
      case ChartPlotSpec.Pie pie -> pie.series();
      case ChartPlotSpec.Pie3D pie -> pie.series();
      case ChartPlotSpec.Radar radar -> radar.series();
      case ChartPlotSpec.Scatter scatter -> scatter.series();
      case ChartPlotSpec.Surface surface -> surface.series();
      case ChartPlotSpec.Surface3D surface -> surface.series();
    };
  }

  private static String member(String field, String name) {
    return field.isEmpty() ? name : field + "." + name;
  }

  private record At(String field, Predicate<Input> test) {
    boolean child(String name, Object value) {
      return matches(value, member(field, name), test);
    }

    boolean file(String name, String path) {
      return test.test(new File(path, member(field, name)));
    }
  }
}
