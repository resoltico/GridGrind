package dev.erst.gridgrind.cli.render;

import dev.erst.gridgrind.cli.command.CliArguments;
import dev.erst.gridgrind.core.catalog.GridGrindRequestSurfaceContractText;
import java.util.List;

/** Request and flag-oriented CLI help sections. */
final class HelpProtocol {
  private HelpProtocol() {}

  static HelpSurfaceReport.CliSection request() {
    return new HelpSurfaceReport.CliSection(
        "Request",
        java.util.stream.Stream.concat(
                GridGrindRequestSurfaceContractText.requestGuidance().stream(),
                java.util.stream.Stream.of(
                    "VERBOSE streams compact JSONL progress events to stderr while the primary"
                        + " response retains its execution journal.",
                    PathGuidance.standardInputRequiresRequestMessage()))
            .toList());
  }

  static HelpSurfaceReport.CliDefinitionSection fileWorkflow() {
    return new HelpSurfaceReport.CliDefinitionSection(
        "File Workflow",
        List.of(
            new HelpSurfaceReport.DefinitionEntry(
                "--request -",
                "Read the JSON request from stdin. Use --execution-root to set the base"
                    + " directory for request-owned paths."),
            new HelpSurfaceReport.DefinitionEntry(
                "--request <path>",
                "read the JSON request from that file; the request file directory owns"
                    + " request-root resolution."),
            new HelpSurfaceReport.DefinitionEntry(
                "--execution-root <path>",
                "required when the request JSON arrives on stdin; relative request-owned"
                    + " paths resolve from that directory."),
            new HelpSurfaceReport.DefinitionEntry(
                "--temp-root <path>",
                "override the scratch-parent path. " + PathGuidance.cliScratchSpaceSummary()),
            new HelpSurfaceReport.DefinitionEntry(
                "No --response flag", "write the primary command output to stdout."),
            new HelpSurfaceReport.DefinitionEntry(
                "Exit status",
                "0 means the command completed successfully; 2 means a CLI argument or"
                    + " request-contract rejection; 1 means an execution, resource, I/O,"
                    + " transport, doctor-finding, or internal failure."),
            new HelpSurfaceReport.DefinitionEntry(
                "--response <path>",
                "write the primary command output to one new file in an existing parent directory."
                    + " Use a path distinct from command inputs and workbook paths."
                    + " JSON-native payloads stay compact by default; pass --pretty when"
                    + " you want indented JSON."
                    + " Without --response, the command payload is the sole stdout"
                    + " content: CommandError for a rejected command, WorkbookResult"
                    + " for execution, or the command's own discovery, help, or doctor"
                    + " payload. With --response, that payload is written to the new"
                    + " file. "
                    + CliArguments.earlyResponseGuidance()
                    + " When stdout is writable, a response-file write failure"
                    + " recovers the already-rendered payload there unchanged and adds one compact transport notice on stderr;"
                    + " GridGrind never moves a primary payload to stderr."),
            new HelpSurfaceReport.DefinitionEntry(
                "Relative CLI flag paths", PathGuidance.cliFlagPathResolutionSummary()),
            new HelpSurfaceReport.DefinitionEntry(
                "Relative request-owned paths", PathGuidance.requestOwnedPathResolutionSummary())));
  }

  static HelpSurfaceReport.CliDefinitionSection flags() {
    return new HelpSurfaceReport.CliDefinitionSection("Options", CliArguments.optionHelp());
  }
}
