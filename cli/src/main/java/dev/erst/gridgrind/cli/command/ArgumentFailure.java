package dev.erst.gridgrind.cli.command;

import dev.erst.gridgrind.core.problem.ResponseReservationFailure;

/** CLI argument failure kinds and the corrective action for each kind. */
enum ArgumentFailure {
  USAGE("Use gridgrind help to inspect commands and supported options."),
  UNSUPPORTED_OPTION("Remove the unsupported option or choose a command that accepts it."),
  DUPLICATE_OPTION("Keep only one occurrence of the duplicated option."),
  MISSING_VALUE("Supply a value immediately after the option."),
  MISSING_REQUEST(
      "Provide a readable request JSON file, or use --request - with an explicit --execution-root."),
  MISSING_GRANT(
      "Create template grant, then authorize the intended input paths, targets and publication."),
  MISSING_STDIN_ROOT("Provide the explicit directory used to resolve stdin request paths."),
  FILE_REQUEST_WITH_ROOT(
      "Remove --execution-root. The request file's directory is already the execution root."),
  CONFLICTING_STDIN("Pass a request file so stdin can carry the payload."),
  RESPONSE_COLLISION(
      "Choose a writable response path distinct from command input and workbook paths."),
  RESPONSE_FILE_REQUIRED("Choose a response file with a filename."),
  RESPONSE_EXISTS(ResponseReservationFailure.EXISTS.resolution()),
  RESPONSE_DIRECTORY(ResponseReservationFailure.DIRECTORY.resolution()),
  RESPONSE_UNWRITABLE(ResponseReservationFailure.UNWRITABLE.resolution()),
  INVALID_PATH("Provide a path in the format supported by the host filesystem."),
  MISSING_RESPONSE_DIRECTORY("Choose a response file in an existing writable directory."),
  DIRECTORY_REQUIRED("Choose an existing directory for this option."),
  RESERVED_DEVICE("Choose a filesystem path whose name is not reserved by Windows."),
  PATH_REQUIRED("Provide a filesystem path instead of standard input."),
  RECIPE_SELECTION("Use gridgrind recipe list for IDs, or gridgrind recipe match for a goal."),
  RECIPE_ASSETS("Use gridgrind recipe materialize with --workspace to include the recipe assets."),
  RECIPE_WORKSPACE("Choose a new workspace directory under a writable parent."),
  CATALOG_SELECTION("Use gridgrind catalog search, then catalog show with an exact qualified ID.");

  private final String resolution;

  ArgumentFailure(String resolution) {
    this.resolution = resolution;
  }

  String resolution() {
    return resolution;
  }
}
