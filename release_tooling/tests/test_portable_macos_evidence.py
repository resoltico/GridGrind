"""Independent fixtures for macOS comparison observations used by packaging and QA."""

import copy
import tempfile
import unittest
from pathlib import Path

from release_tooling.portable_macos_evidence import refusal, verify_comparisons, verify_observations
from release_tooling.release_candidate import read_json, sha_file, write_json

EXAMPLES = Path(__file__).resolve().parents[2] / "examples"


def macos_refusal_fixture(command, argument, message):
    return {
        "protocolVersion": 2,
        "command": command,
        "status": "REJECTED",
        "problems": [
            {
                "code": "INVALID_ARGUMENTS",
                "message": message,
                "context": {"type": "PARSE_ARGUMENTS", "argument": {"type": "NAMED", "argument": argument}},
            }
        ],
    }


def macos_comparison_fixture(version):
    base = {"protocolVersion": 2}
    denied = macos_refusal_fixture(
        "recipe materialize", "--workspace", "Workspace already exists: <trial>/workflow µ [$;()]"
    )
    conflict = macos_refusal_fixture(
        "run", "--request", "STANDARD_INPUT-authored values require --request <file> so stdin can carry the payload."
    )
    names = ("custom-xml-assets/custom-xml-mapping.xlsx", "custom-xml-assets/custom-xml-update.xml")
    files = {name: sha_file(EXAMPLES / name)[7:] for name in names}
    files["custom-xml-request.json"] = "5" * 64
    preview_sha = "8" * 64
    parts = {"[Content_Types].xml": "1" * 64, "xl/workbook.xml": "2" * 64, "xl/worksheets/sheet1.xml": "3" * 64}
    cases = {
        "startup": {**base, "version": version},
        "static": {**base, "valid": True, "problems": []},
        "bound": {**base, "valid": True, "problems": []},
        "native-recipe": read_json(EXAMPLES / "custom-xml-request.json"),
        "recipe-occupied": denied,
        "recipe-files": files,
        "stdin-conflict": conflict,
        "occupied-response": macos_refusal_fixture(
            "run", "--response", "The response file already exists at <trial>/occupied.json."
        ),
        "invalid-zip": {**base, "status": "FAILED", "problem": {"code": "WORKBOOK_NOT_OPENABLE"}},
        "security": {"encryption": "ENCRYPTED", "signature": "VALID"},
        "stream-workbook": parts,
        "font-workbook": {**parts, "xl/drawings/vmlDrawing0.vml": "9" * 64, "xl/media/image1.png": preview_sha},
    }
    for case, backend in {
        "full": "FULL_XSSF",
        "event": "EVENT_READ",
        "stream": "STREAMING_WRITE",
        "stdin": "FULL_XSSF",
        "font": "FULL_XSSF",
    }.items():
        cases[case] = {
            **base,
            "status": "SUCCEEDED",
            "evidence": {"admission": {"executionStrategy": {"backend": backend}}},
        }
        if case in ("full", "event", "stdin"):
            cases[case]["inspections"] = [
                {"type": "GET_WORKBOOK_SUMMARY", "workbook": {"sheetNames": ["Template", "Summary"]}}
            ]
    cases["stream"]["persistence"] = {"publication": {"status": "PUBLISHED", "sha256": "4" * 64, "byteSize": 123}}
    cases["font"]["persistence"] = {
        "publication": {"status": "PUBLISHED", "sha256": "<verified-raw-sha256>", "byteSize": "<verified-raw-size>"}
    }
    cases["font"]["inspections"] = [
        {
            "drawingObjects": [
                {
                    "name": "BudgetSignature",
                    "type": "SIGNATURE_LINE",
                    "setup": {"setupId": "<generated-setup-id>"},
                    "preview": {"format": "PNG", "byteSize": 123, "sha256": preview_sha},
                }
            ]
        }
    ]
    return cases


class MacosComparisonTest(unittest.TestCase):
    def test_exact_native_observations_pass(self):
        verify_comparisons(macos_comparison_fixture("0.80.0"), "0.80.0")

    def test_equal_but_incorrect_case_names_or_values_cannot_pass(self):
        for mutation in ("missing", "added", "wrong-version", "boolean-protocol", "wrong-backend"):
            with self.subTest(mutation=mutation):
                cases = macos_comparison_fixture("0.80.0")
                if mutation == "missing":
                    del cases["stdin-conflict"]
                elif mutation == "added":
                    cases["extra"] = None
                elif mutation == "wrong-version":
                    cases["startup"]["version"] = "0.79.0"
                elif mutation == "boolean-protocol":
                    cases["startup"]["protocolVersion"] = True
                else:
                    cases["event"]["evidence"]["admission"]["executionStrategy"]["backend"] = "FULL_XSSF"
                with self.assertRaises(ValueError):
                    verify_comparisons(cases, "0.80.0")

    def test_role_refuses_matching_placeholders_and_comparison_type_aliases(self):
        proof = Path(self.enterContext(tempfile.TemporaryDirectory()))
        packaging = proof / "receipt.json"
        write_json(packaging, {"package": {"version": "0.80.0"}})
        placeholders = {str(i): "matches" for i in range(17)}
        for name in ("full-jdk", "installed", "extracted"):
            write_json(proof / f"{name}.json", placeholders)
        with self.assertRaisesRegex(ValueError, "contract fields"):
            verify_observations(proof, packaging)

        reference = macos_comparison_fixture("0.80.0")
        for name in ("full-jdk", "installed", "extracted"):
            path = proof / f"{name}.json"
            path.unlink()
            data = copy.deepcopy(reference)
            if name == "installed":
                data["startup"]["protocolVersion"] = 2.0
                self.assertEqual(data, reference)  # Python equality aliases integers and floats.
            write_json(path, data)
        with self.assertRaisesRegex(ValueError, "Portable comparison evidence differs"):
            verify_observations(proof, packaging)

    def test_refusals_and_artifact_digests_must_identify_the_intended_witnesses(self):
        reference = macos_comparison_fixture("0.80.0")
        changes = (
            ("recipe-files", "custom-xml-assets/custom-xml-update.xml", "6" * 64, "recipe asset differs"),
            ("occupied-response", "command", "version", "Missing macOS refusal"),
            ("security", "signature", "INVALID", "signature of the encrypted workbook"),
            ("font-workbook", "xl/media/image1.png", "6" * 64, "signature preview"),
            ("stream-workbook", "xl/workbook.xml", True, "part digest"),
        )
        for case, key, value, reason in changes:
            with self.subTest(case=case):
                data = copy.deepcopy(reference)
                data[case][key] = value
                with self.assertRaisesRegex(ValueError, reason):
                    verify_comparisons(data, "0.80.0")

    def test_occupied_response_requires_the_argument_refusal_and_path(self):
        for invalid in (
            {"reason": "RESPONSE_PATH_EXISTS", "wroteTo": "NOT_DELIVERED", "responsePath": "<trial>/occupied.json"},
            macos_refusal_fixture("run", "--response", "The response file already exists at <trial>/other.json."),
            macos_refusal_fixture("run", "--request", "The response file already exists at <trial>/occupied.json."),
        ):
            with self.subTest(witness=invalid):
                reference = macos_comparison_fixture("0.80.0")
                reference["occupied-response"] = invalid
                with self.assertRaisesRegex(ValueError, "macOS refusal|macOS response refusal"):
                    verify_comparisons(reference, "0.80.0")

    def test_native_denial_text_without_the_typed_refusal_is_rejected(self):
        message = "recipe directory publication requires native access"
        with self.assertRaisesRegex(ValueError, "Missing macOS refusal"):
            refusal({"message": message}, "recipe materialize", "--workspace")
        with self.assertRaisesRegex(ValueError, "did not identify --workspace"):
            refusal(
                macos_refusal_fixture("recipe materialize", "--request", message), "recipe materialize", "--workspace"
            )


if __name__ == "__main__":
    unittest.main()
