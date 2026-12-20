"""Validate the existing native macOS workbook and installer observations."""

import re

from release_tooling import qualify_macos_lifecycle as lifecycle
from release_tooling.portable_archive import ROOT, SHA
from release_tooling.portable_workbook_evidence import RECIPE_FILES, RECIPE_WORKSPACE, verify_response
from release_tooling.release_candidate import canonical, exact, read_json, relative, require, sha_file

RECEIPT = "portable-candidate.json"
COMPARISONS = ("full-jdk.json", "installed.json", "extracted.json")
FILES = {*COMPARISONS, "identity.json", "installer-controls.log", "native-denial.stdout", "lifecycle/lifecycle.json"}
FOLDER = "evidence/macos"
CASES = frozenset(
    {
        "startup",
        "static",
        "bound",
        "full",
        "event",
        "stream",
        "stream-workbook",
        "native-recipe",
        "recipe-occupied",
        "recipe-files",
        "stdin",
        "stdin-conflict",
        "occupied-response",
        "invalid-zip",
        "font",
        "font-workbook",
        "security",
    }
)
RECIPE_PLAN = "custom-xml-request.json"
WORKBOOK_PARTS = {"[Content_Types].xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml"}


def refusal(response, command, argument):
    require(
        isinstance(response, dict)
        and type(response.get("protocolVersion")) is int
        and response["protocolVersion"] == 2
        and response.get("status") == "REJECTED"
        and response.get("command") == command,
        f"Missing macOS refusal for {command}",
    )
    problems = response.get("problems")
    require(
        isinstance(problems, list) and len(problems) == 1 and isinstance(problems[0], dict),
        f"Expected one macOS refusal witness for {command}",
    )
    problem = problems[0]
    require(
        problem.get("code") == "INVALID_ARGUMENTS"
        and isinstance(problem.get("message"), str)
        and problem.get("context") == {"type": "PARSE_ARGUMENTS", "argument": {"type": "NAMED", "argument": argument}},
        f"macOS refusal did not identify {argument}",
    )
    return problem["message"]


def verify_occupied_response(response, path="<trial>/occupied.json"):
    message = refusal(response, "run", "--response")
    require(
        message == f"The response file already exists at {path}.",
        "macOS response refusal did not identify the occupied destination",
    )


def part_digests(parts, required):
    require(
        isinstance(parts, dict) and required <= set(parts) and len(parts) <= 64,
        "macOS workbook evidence is missing required parts",
    )
    for path, digest in parts.items():
        relative(path)
        require(isinstance(digest, str) and SHA.fullmatch(digest), f"Invalid macOS workbook part digest: {path}")


def workbook_publication(response):
    persistence = response.get("persistence")
    require(isinstance(persistence, dict), "Missing macOS workbook persistence observation")
    result = persistence.get("publication")
    require(
        isinstance(result, dict) and result.get("status") == "PUBLISHED",
        "macOS evidence did not observe workbook publication",
    )
    return result


def verify_comparisons(reference, version):
    exact(reference, CASES)
    for case in ("startup", "static", "bound", "full", "event", "stream", "native-recipe", "invalid-zip", "font"):
        verify_response(reference[case], case, version)
    verify_response(reference["stdin"], "full", version)
    recipe = refusal(reference["recipe-occupied"], "recipe materialize", "--workspace")
    require(
        recipe == f"Workspace already exists: <trial>/{RECIPE_WORKSPACE}",
        "macOS recipe refusal did not identify the occupied workspace",
    )
    stdin = refusal(reference["stdin-conflict"], "run", "--request")
    require(
        "STANDARD_INPUT-authored values require --request <file>" in stdin,
        "macOS stdin refusal did not identify the authority conflict",
    )
    verify_occupied_response(reference["occupied-response"])
    require(
        reference["security"] == {"encryption": "ENCRYPTED", "signature": "VALID"},
        "macOS evidence did not revalidate the signature of the encrypted workbook",
    )

    files = reference["recipe-files"]
    exact(files, RECIPE_FILES)
    require(
        isinstance(files[RECIPE_PLAN], str)
        and SHA.fullmatch(files[RECIPE_PLAN])
        and canonical(reference["native-recipe"]) == canonical(read_json(ROOT / "examples" / RECIPE_PLAN)),
        "macOS recipe plan differs from the committed fixture",
    )
    for name in set(RECIPE_FILES) - {RECIPE_PLAN}:
        require(files[name] == sha_file(ROOT / "examples" / name)[7:], f"macOS recipe asset differs: {name}")

    stream = workbook_publication(reference["stream"])
    require(
        type(stream.get("byteSize")) is int
        and stream["byteSize"] > 0
        and isinstance(stream.get("sha256"), str)
        and SHA.fullmatch(stream["sha256"]),
        "macOS stream evidence did not measure a published workbook",
    )
    part_digests(reference["stream-workbook"], WORKBOOK_PARTS)

    font = reference["font"]
    inspections = font.get("inspections")
    require(
        isinstance(inspections, list) and len(inspections) == 1 and isinstance(inspections[0], dict),
        "Missing macOS font inspection",
    )
    drawings = inspections[0].get("drawingObjects")
    require(
        isinstance(drawings, list) and len(drawings) == 1 and isinstance(drawings[0], dict),
        "Missing macOS font signature drawing",
    )
    drawing = drawings[0]
    preview, setup = drawing.get("preview"), drawing.get("setup")
    publication = workbook_publication(font)
    parts = reference["font-workbook"]
    part_digests(parts, WORKBOOK_PARTS | {"xl/drawings/vmlDrawing0.vml"})
    require(
        publication.get("byteSize") == "<verified-raw-size>"
        and publication.get("sha256") == "<verified-raw-sha256>"
        and drawing.get("name") == "BudgetSignature"
        and drawing.get("type") == "SIGNATURE_LINE"
        and isinstance(setup, dict)
        and setup.get("setupId") == "<generated-setup-id>"
        and isinstance(preview, dict)
        and preview.get("format") == "PNG"
        and type(preview.get("byteSize")) is int
        and preview["byteSize"] > 0
        and any(path.startswith("xl/media/") and value == preview.get("sha256") for path, value in parts.items()),
        "macOS font evidence did not identify the measured signature preview",
    )


CONTROL_TESTS = {
    "TestInstallLifecycle",
    "TestInterruptedInstall",
    "TestInterruptedRemoval",
    "TestRefusesOldLayout",
    "TestRefusesForeignEntry",
    "TestRefusesUnsafeDirectory",
}


def verify_observations(proof, packaging):
    receipt = read_json(packaging, 16 * 1024)
    reference, installed, extracted = (read_json(proof / name) for name in COMPARISONS)
    require(
        canonical(reference) == canonical(installed) == canonical(extracted), "Portable comparison evidence differs"
    )
    verify_comparisons(reference, receipt["package"]["version"])
    controls = (proof / "installer-controls.log").read_text()
    passed = re.findall(r"^--- PASS: (Test\w+) \([^)]+\)$", controls, re.M)
    require(
        CONTROL_TESTS.issubset(passed)
        and re.search(r"^PASS$", controls, re.M)
        and not re.search(r"^FAIL", controls, re.M),
        "Missing passing native installer controls",
    )
    observed = read_json(proof / "identity.json")
    require(
        observed["candidate"] == receipt and re.search(r"^ProductVersion:\s*15\.", observed["os"], re.M),
        "Portable evidence must qualify the exact assets on the macOS 15 baseline",
    )
    denial = read_json(proof / "native-denial.stdout", 16 * 1024)
    require(
        "requires native access" in refusal(denial, "recipe materialize", "--workspace"),
        "Missing native denial witness",
    )
    lifecycle_record = proof / "lifecycle/lifecycle.json"
    require(lifecycle_record.is_file(), "Missing exact installer lifecycle evidence")
    lifecycle.verify_evidence(read_json(lifecycle_record), receipt["package"], sha_file(packaging)[7:])
    return observed, sorted(reference), len(passed)


def verify_role(payload, proof, reconstructed):
    packaging = payload / RECEIPT
    observed, controls, _ = verify_observations(payload / FOLDER, packaging)
    require(observed["host"] == proof["host"], "macOS evidence was measured on a different host")
    require(reconstructed == observed["candidate"], "macOS receipt differs from the independently verified package")
    return {RECEIPT, *(f"{FOLDER}/{name}" for name in FILES)}, controls
