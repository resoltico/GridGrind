package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.cli.render.HelpSurfaceReport;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.EnumMap;
import java.util.EnumSet;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.Objects;
import java.util.Optional;
import java.util.Set;

/** Parses explicit subcommands directly into typed host operations. */
public final class CliArguments {
  private CliArguments() {}

  static CliCommand parse(String[] args) {
    return parseInvocation(args).command();
  }

  @SuppressWarnings("PMD.UseConcurrentHashMap") // Each invocation owns its enum-keyed options.
  static CliInvocation parseInvocation(String[] args) {
    Objects.requireNonNull(args, "args must not be null");
    if (args.length == 0) {
      return new CliInvocation(
          new CliCommand.Help(CliCommand.HelpTopic.OVERVIEW, Optional.empty()),
          Optional.empty(),
          Optional.empty(),
          false);
    }
    String commandToken = args[0];
    if ("/?".equals(commandToken)) {
      throw new CliArgumentsException(commandToken, "Use gridgrind help (or --help) for usage");
    }
    CommandName operation =
        CommandName.forToken(commandToken)
            .orElseThrow(() ->
                new CliArgumentsException(
                    commandToken, "Unknown command: " + commandToken + ". Use gridgrind help."));
    String primary = operation.token();
    Map<Option, String> values = new EnumMap<>(Option.class);
    List<String> operands = new ArrayList<>();
    CliArgumentsException refusal = null;
    Set<Option> ambiguousPaths = EnumSet.noneOf(Option.class);
    boolean authoredFor = false;
    int index = 1;
    while (index < args.length) {
      String token = args[index];
      index++;
      if (CommandName.isHelpOption(token)) {
        if (refusal == null) return commandHelp(operation);
        continue;
      }
      authoredFor |= Option.FOR.token.equals(Option.nameOf(token));
      try {
        index = readToken(args, index, token, primary, operands, values);
      } catch (CliArgumentsException failure) {
        // Keep the first refusal while recognizing the remaining options in their usual grammar.
        if (refusal == null) refusal = failure;
        recordAmbiguousPath(args, index, failure, ambiguousPaths);
      }
    }

    boolean pretty = values.remove(Option.PRETTY) != null;
    Optional<Path> response = Optional.empty();
    try {
      response = path(values, Option.RESPONSE);
    } catch (CliArgumentsException failure) {
      if (refusal == null) refusal = failure;
    }
    List<Option> protectedPaths = protectedPaths(operation);
    boolean readsRequest =
        operation == CommandName.RUN
            || operation == CommandName.DOCTOR
            || (operation == CommandName.TEMPLATE
                && !operands.isEmpty()
                && "grant".equals(operands.getFirst())
                && authoredFor);
    if (refusal != null) {
      if (!readsRequest
          && !ambiguousPaths.contains(Option.RESPONSE)
          && protectedPaths.stream().noneMatch(ambiguousPaths::contains)) {
        recordRefusalDestination(refusal, operation, operands, values, protectedPaths, response);
      }
      throw refusal;
    }
    try {
      validateResponsePath(response, values, protectedPaths);
      Optional<CliOutputFormat> format =
          Optional.ofNullable(values.get(Option.FORMAT)).map(CliOutputFormat::parse);
      CliCommand command = command(operation, primary, operands, values, response);
      CliRenderOptionValidation.validate(command, format);
      return new CliInvocation(command, response, format, pretty);
    } catch (CliArgumentsException failure) {
      if (!readsRequest) {
        recordRefusalDestination(failure, operation, operands, values, protectedPaths, response);
      }
      throw failure;
    }
  }

  private static int readToken(
      String[] args,
      int next,
      String token,
      String command,
      List<String> operands,
      Map<Option, String> values) {
    if (!token.startsWith("-")) {
      String name = operandName(command, operands);
      if (token.isBlank()) throw new CliArgumentsException(name, name + " must not be blank");
      operands.add(token);
      return next;
    }
    Option option = Option.forToken(token);
    if (values.containsKey(option)) {
      throw new CliArgumentsException(
          token, "Duplicate argument: " + token, ArgumentFailure.DUPLICATE_OPTION);
    }
    if (option == Option.DETAILS || option == Option.PRETTY) {
      values.put(option, "true");
      return next;
    }
    int valueIndex = CliPathArguments.nextValueIndex(args, next - 1, token);
    String value = args[valueIndex];
    if (value.startsWith("--") || (option == Option.RESPONSE && CommandName.isHelpOption(value))) {
      throw new CliArgumentsException(
          token, "Missing value for " + token, ArgumentFailure.MISSING_VALUE);
    }
    values.put(option, CliPathArguments.requireNonBlankValue(token, value, token.substring(2)));
    return valueIndex + 1;
  }

  private static void recordAmbiguousPath(
      String[] args, int next, CliArgumentsException failure, Set<Option> ambiguousPaths) {
    // When a value is missing before a recognized option, no input path is concealed.
    boolean followedByOption =
        failure.failure() == ArgumentFailure.MISSING_VALUE
            && next < args.length
            && (Option.find(args[next]).isPresent() || CommandName.isHelpOption(args[next]));
    Option.find(Option.nameOf(failure.argument()))
        .filter(option -> option == Option.RESPONSE || !followedByOption)
        .ifPresent(ambiguousPaths::add);
  }

  private static List<Option> protectedPaths(CommandName operation) {
    return switch (operation) {
      case RUN, DOCTOR ->
          List.of(
              Option.REQUEST,
              Option.GRANT,
              Option.SECRETS_PROVIDER,
              Option.EXECUTION_ROOT,
              Option.TEMP_ROOT);
      case TEMPLATE -> List.of(Option.FOR);
      default -> List.of();
    };
  }

  private static void validateResponsePath(
      Optional<Path> response, Map<Option, String> values, List<Option> protectedPaths) {
    if (response.isEmpty()) return;
    for (Option option : protectedPaths) {
      Optional<Path> path =
          Optional.ofNullable(values.get(option))
              .map(value ->
                  CliPathArguments.parsePathValue(
                      option.token, value, option.token.substring(2), option == Option.REQUEST));
      if (option != Option.REQUEST || !CliPathArguments.isStandardInputPath(path)) {
        CliExecutionArgumentValidation.requireDistinctResponse(response, path, option.token);
      }
    }
  }

  private static void recordRefusalDestination(
      CliArgumentsException refusal,
      CommandName operation,
      List<String> operands,
      Map<Option, String> values,
      List<Option> protectedPaths,
      Optional<Path> response) {
    if (Option.RESPONSE.token.equals(refusal.argument())
        || isRecipeMaterialization(operation, operands)) return;
    try {
      validateResponsePath(response, values, protectedPaths);
      refusal.setResponsePath(response);
    } catch (CliArgumentsException ignored) {
      // Keep the original refusal when the destination cannot be used safely.
    }
  }

  private static boolean isRecipeMaterialization(CommandName operation, List<String> operands) {
    return operation == CommandName.RECIPE
        && !operands.isEmpty()
        && "materialize".equals(operands.getFirst());
  }

  /** Selects a validated response destination when startup fails before CLI dispatch. */
  public static Optional<Path> failureResponsePath(String[] args) {
    try {
      return parseInvocation(args).earlyResponsePath();
    } catch (CliArgumentsException refusal) {
      return refusal.responsePath();
    } catch (IllegalArgumentException refusal) {
      return Optional.empty();
    }
  }

  private static CliInvocation commandHelp(CommandName operation) {
    return new CliInvocation(
        new CliCommand.Help(operation.helpTopic(), Optional.empty()),
        Optional.empty(),
        Optional.empty(),
        false);
  }

  private static CliCommand command(
      CommandName operation,
      String primary,
      List<String> operands,
      Map<Option, String> values,
      Optional<Path> response) {
    return switch (operation) {
      case RUN, DOCTOR -> execution(primary, operands, values, response);
      case HELP -> help(operands, values, response);
      case VERSION -> {
        noOperands(primary, operands);
        allow(primary, values, Option.RESPONSE, Option.FORMAT);
        yield new CliCommand.Version(response);
      }
      case LICENSE -> {
        noOperands(primary, operands);
        allow(primary, values, Option.RESPONSE, Option.FORMAT);
        yield new CliCommand.License(response);
      }
      case TEMPLATE -> {
        oneOperand(primary, operands);
        yield switch (operands.getFirst()) {
          case "request" -> {
            allow("template request", values, Option.RESPONSE);
            yield new CliCommand.TemplateRequest(response);
          }
          case "grant" -> {
            allow("template grant", values, Option.RESPONSE, Option.FOR);
            yield new CliCommand.TemplateGrant(path(values, Option.FOR), response);
          }
          default ->
              throw new CliArgumentsException("document", "template requires request or grant");
        };
      }
      case SCHEMA -> {
        allow(primary, values, Option.RESPONSE);
        oneOperand(primary, operands);
        dev.erst.gridgrind.json.schema.JsonSchemas.Document document;
        try {
          document =
              dev.erst.gridgrind.json.schema.JsonSchemas.Document.valueOf(
                  operands.getFirst().toUpperCase(Locale.ROOT));
        } catch (IllegalArgumentException failure) {
          throw new CliArgumentsException(
              "document", "schema requires request, grant, or response", failure);
        }
        yield new CliCommand.Schema(document, response);
      }
      case CATALOG -> catalog(operands, values, response);
      case RECIPE -> recipe(operands, values, response);
    };
  }

  private static CliCommand help(
      List<String> operands, Map<Option, String> values, Optional<Path> response) {
    allow("help", values, Option.RESPONSE, Option.FORMAT);
    if (operands.size() > 1) throw unexpected("help", operands);
    CliCommand.HelpTopic topic;
    try {
      topic =
          operands.isEmpty()
              ? CliCommand.HelpTopic.OVERVIEW
              : CliCommand.HelpTopic.valueOf(operands.getFirst().toUpperCase(Locale.ROOT));
    } catch (IllegalArgumentException failure) {
      throw new CliArgumentsException(
          "topic", "Choose overview, protocol, guidance, or a command name for help.", failure);
    }
    return new CliCommand.Help(topic, response);
  }

  private static CliCommand execution(
      String primary, List<String> operands, Map<Option, String> values, Optional<Path> response) {
    noOperands(primary, operands);
    allow(
        primary,
        values,
        Option.REQUEST,
        Option.GRANT,
        Option.EXECUTION_ROOT,
        Option.TEMP_ROOT,
        Option.SECRETS_PROVIDER,
        Option.RESPONSE);
    require(values, Option.REQUEST, primary, ArgumentFailure.MISSING_REQUEST);
    if ("run".equals(primary))
      require(values, Option.GRANT, primary, ArgumentFailure.MISSING_GRANT);
    Optional<Path> request = path(values, Option.REQUEST);
    Optional<Path> executionRoot = path(values, Option.EXECUTION_ROOT);
    Optional<Path> grant = path(values, Option.GRANT);
    CliExecutionArgumentValidation.validateRequestRoot(request, executionRoot);
    return "run".equals(primary)
        ? new CliCommand.Run(
            request,
            executionRoot,
            path(values, Option.TEMP_ROOT),
            grant,
            path(values, Option.SECRETS_PROVIDER),
            response)
        : new CliCommand.Doctor(
            request,
            executionRoot,
            path(values, Option.TEMP_ROOT),
            grant,
            path(values, Option.SECRETS_PROVIDER),
            response);
  }

  private static CliCommand catalog(
      List<String> operands, Map<Option, String> values, Optional<Path> response) {
    allow("catalog", values, Option.RESPONSE);
    if (operands.isEmpty()) return new CliCommand.CatalogIndex(response);
    if (operands.size() != 2) throw unexpected("catalog", operands);
    return switch (operands.getFirst()) {
      case "search" -> new CliCommand.CatalogSearch(operands.get(1), response);
      case "show" -> new CliCommand.CatalogShow(operands.get(1), response);
      default ->
          throw new CliArgumentsException(
              operands.getFirst(), "catalog requires search <text> or show <group>:<id>");
    };
  }

  private static CliCommand recipe(
      List<String> operands, Map<Option, String> values, Optional<Path> response) {
    if (operands.isEmpty()) {
      throw new CliArgumentsException(
          "recipe", "recipe requires list, show, match, or materialize");
    }
    String action = operands.getFirst();
    if ("list".equals(action)) {
      allow("recipe list", values, Option.RESPONSE);
      if (operands.size() != 1) throw unexpected("recipe list", operands);
      return new CliCommand.RecipeList(response);
    }
    if (operands.size() != 2) throw unexpected("recipe " + action, operands);
    if ("materialize".equals(action)) {
      allow("recipe materialize", values, Option.WORKSPACE);
      require(values, Option.WORKSPACE, "recipe materialize", ArgumentFailure.RECIPE_WORKSPACE);
      return new CliCommand.RecipeMaterialize(
          operands.get(1), path(values, Option.WORKSPACE).orElseThrow());
    }
    if ("show".equals(action)) allow("recipe show", values, Option.RESPONSE, Option.DETAILS);
    else allow("recipe " + action, values, Option.RESPONSE);
    return switch (action) {
      case "show" ->
          new CliCommand.RecipeShow(operands.get(1), values.containsKey(Option.DETAILS), response);
      case "match" -> new CliCommand.RecipeMatch(operands.get(1), response);
      default ->
          throw new CliArgumentsException(
              action, "recipe requires list, show, match, or materialize");
    };
  }

  /** Recognizes pretty output before parsing, for failure reporting. */
  public static boolean prettyJsonHint(String[] args) {
    return java.util.Arrays.stream(args).anyMatch(Option.PRETTY.token::equals);
  }

  private static String operandName(String command, List<String> preceding) {
    if (preceding.isEmpty()) return command;
    return switch (preceding.getFirst()) {
      case "show", "materialize" -> "id";
      case "search", "match" -> "text";
      default -> command;
    };
  }

  private static Optional<Path> path(Map<Option, String> values, Option option) {
    return Optional.ofNullable(values.get(option))
        .map(value ->
            CliPathArguments.requirePathValue(
                option.token,
                value,
                option.token.substring(2) + " path",
                option == Option.REQUEST));
  }

  private static void require(
      Map<Option, String> values, Option option, String command, ArgumentFailure failure) {
    if (!values.containsKey(option)) {
      throw new CliArgumentsException(option.token, command + " requires " + option.token, failure);
    }
  }

  private static void allow(String command, Map<Option, String> values, Option... allowed) {
    Set<Option> supported = Set.of(allowed);
    for (Option option : values.keySet()) {
      if (!supported.contains(option)) {
        throw CliArgumentsException.unsupportedOption(option.token, command);
      }
    }
  }

  private static void noOperands(String command, List<String> operands) {
    if (!operands.isEmpty()) throw unexpected(command, operands);
  }

  private static void oneOperand(String command, List<String> operands) {
    if (operands.size() != 1) throw unexpected(command, operands);
  }

  private static CliArgumentsException unexpected(String command, List<String> operands) {
    return new CliArgumentsException(
        command, "Unexpected operands for " + command + ": " + String.join(" ", operands));
  }

  /** Describes where to read requests' pre-intake refusals. */
  public static String earlyResponseGuidance() {
    return "Run, doctor and template grant --for send early refusals to stdout before usable workbook fragments are decoded.";
  }

  /** Returns help entries from the exact parser option vocabulary. */
  public static List<HelpSurfaceReport.DefinitionEntry> optionHelp() {
    return java.util.Arrays.stream(Option.values())
        .map(option -> new HelpSurfaceReport.DefinitionEntry(option.token, option.description))
        .toList();
  }

  /** Renders the parser's option spellings into the supported command forms. */
  public static List<String> usageLines() {
    String response = "[" + Option.RESPONSE.token + " <path>]";
    String pretty = "[" + Option.PRETTY.token + "]";
    String format = "[" + Option.FORMAT.token + " text|structured]";
    return List.of(
        "gridgrind run "
            + Option.REQUEST.token
            + " <path|-> "
            + Option.GRANT.token
            + " <path> "
            + response
            + " "
            + pretty,
        "gridgrind doctor "
            + Option.REQUEST.token
            + " <path|-> ["
            + Option.GRANT.token
            + " <path>] "
            + response
            + " "
            + pretty,
        "gridgrind catalog [search <text> | show <group>:<id>] " + response + " " + pretty,
        "gridgrind schema request|grant|response " + response + " " + pretty,
        "gridgrind recipe list | show <ID> | match <text> " + response + " " + pretty,
        "gridgrind recipe materialize <ID> "
            + Option.WORKSPACE.token
            + " <new-directory> "
            + pretty,
        "gridgrind template request " + response + " " + pretty,
        "gridgrind template grant ["
            + Option.FOR.token
            + " <request-path>] "
            + response
            + " "
            + pretty,
        "gridgrind help [overview|protocol|guidance|command] "
            + response
            + " "
            + format
            + " "
            + pretty,
        "gridgrind version " + response + " " + format + " " + pretty,
        "gridgrind license " + response + " " + format + " " + pretty,
        "Use --help or -h for overview help, or place either option after a command for its usage.",
        "As the first argument, --version selects version.",
        "For stdin requests use "
            + Option.REQUEST.token
            + " - with "
            + Option.EXECUTION_ROOT.token
            + " <directory>.",
        "Run and doctor also accept "
            + Option.TEMP_ROOT.token
            + " and "
            + Option.SECRETS_PROVIDER.token
            + " paths.");
  }

  /** Exact option vocabulary shared by parsing and help. */
  private enum Option {
    REQUEST(
        "--request", "Request JSON path; '-' reads stdin and requires an explicit execution root."),
    FOR("--for", "Derive a reviewable grant draft for one request JSON file."),
    GRANT(
        "--grant",
        "Explicit authority document; required for run and optional for static doctor analysis."),
    RESPONSE(
        "--response",
        "Primary output path distinct from inputs and workbooks. " + earlyResponseGuidance()),
    EXECUTION_ROOT(
        "--execution-root", "Resolution root for stdin requests; cannot accompany a file request."),
    TEMP_ROOT("--temp-root", "Parent directory for a private per-run scratch directory."),
    SECRETS_PROVIDER(
        "--secrets-provider", "Directory containing secret files, resolved by the host."),
    WORKSPACE("--workspace", "New directory atomically populated by recipe materialize."),
    DETAILS("--details", "Return recipe metadata and request profile with recipe show."),
    FORMAT("--format", "text or structured output for help, version and license."),
    PRETTY("--pretty", "Indent JSON output.");
    private final String token;
    private final String description;

    Option(String token, String description) {
      this.token = token;
      this.description = description;
    }

    private static Option forToken(String token) {
      String name = nameOf(token);
      if (!name.equals(token)) {
        throw new CliArgumentsException(
            token, "Use a space between the option and its value: " + name + " <value>");
      }
      return find(token)
          .orElseThrow(() -> new CliArgumentsException(token, "Unknown option: " + token));
    }

    private static String nameOf(String token) {
      int separator = token.indexOf('=');
      return token.startsWith("--") && separator >= 0 ? token.substring(0, separator) : token;
    }

    private static Optional<Option> find(String token) {
      return java.util.Arrays.stream(values())
          .filter(option -> option.token.equals(token))
          .findFirst();
    }
  }
}
