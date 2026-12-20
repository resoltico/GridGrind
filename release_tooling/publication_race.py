"""Check that independent GridGrind processes cannot publish the same stale workbook view."""

import argparse
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import xml.etree.ElementTree as ET
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

OPERATIONS = ["ENSURE_SHEET", "SET_CELL"]
SHEET = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def command(launcher: Path, request: Path, grant: Path) -> list[str]:
    prefix = (
        [os.environ.get("JAVA_HOME", "") + "/bin/java", "-jar", str(launcher)]
        if launcher.suffix == ".jar"
        else [str(launcher)]
    )
    return prefix + ["run", "--request", str(request), "--grant", str(grant)]


def invoke(launcher: Path, request: Path, grant: Path, root: Path) -> dict:
    result = subprocess.run(command(launcher, request, grant), cwd=root, capture_output=True, timeout=90)
    try:
        response = json.loads(result.stdout)
    except (ValueError, UnicodeDecodeError) as failure:
        raise AssertionError(
            f"GridGrind did not return JSON: exit={result.returncode} stderr={result.stderr[:300]!r}"
        ) from failure
    return response


def grant(publication: dict, source: Path | None = None) -> dict:
    return {
        "protocolVersion": 2,
        "maxInputSnapshotBytes": 10_000_000 if source else 0,
        "readableResources": [{"type": "FILE", "path": str(source)}] if source else [],
        "operationIds": OPERATIONS,
        "targetAuthority": {"type": "WORKBOOK_WIDE"},
        "publicationAuthority": publication,
        "allowedSecretReferences": [],
        "acceptancePolicy": {"type": "MINIMUM_ONLY"},
    }


def request(source: Path | None, writer: int) -> dict:
    steps = (
        []
        if source
        else [
            {"stepId": "sheet", "target": {"type": "SHEET_BY_NAME", "name": "Data"}, "action": {"type": "ENSURE_SHEET"}}
        ]
    )
    steps.append(
        {
            "stepId": "cell",
            "target": {"type": "CELL_BY_ADDRESS", "sheetName": "Data", "address": f"A{writer + 1}"},
            "action": {
                "type": "SET_CELL",
                "value": {"type": "TEXT", "value": {"type": "INLINE", "text": f"writer-{writer}"}},
            },
        }
    )
    return {
        "protocolVersion": 2,
        "source": {"type": "EXISTING", "path": str(source)} if source else {"type": "NEW"},
        "persistence": {
            "type": "OVERWRITE",
            "security": {"encryption": {"type": "NONE"}, "signature": {"type": "NONE"}},
        }
        if source
        else {"type": "SAVE_AS", "path": "source.xlsx", "ifExists": "REJECT"},
        "steps": steps,
    }


def write_json(path: Path, document: dict) -> Path:
    path.write_text(json.dumps(document, ensure_ascii=False), encoding="utf-8")
    return path


def publication(response: dict) -> str:
    return (response.get("persistence") or {}).get("publication", {}).get("status", "MISSING")


def verify_trial(trial: int, responses: list[dict], seed_digest: str, final: bytes) -> int:
    statuses = [publication(response) for response in responses]
    if sorted(statuses) not in (["NOT_ATTEMPTED", "PUBLISHED"], ["PUBLISHED", "PUBLISHED"]):
        raise AssertionError(f"Trial {trial}: unexpected publication outcomes {statuses}")

    successors = {}
    written = {"A1": "writer-0"}
    for writer, response in enumerate(responses, start=1):
        if publication(response) != "PUBLISHED":
            continue
        inputs = response.get("evidence", {}).get("admission", {}).get("materializedInputs", [])
        sources = [entry.get("sha256") for entry in inputs if entry.get("role") == "source"]
        output = response["persistence"]["publication"].get("sha256")
        if len(sources) != 1 or not all(
            isinstance(digest, str) and re.fullmatch(r"[0-9a-f]{64}", digest) for digest in [*sources, output]
        ):
            raise AssertionError(f"Trial {trial}: writer {writer} lacks complete digest evidence")
        source = sources[0]
        if source in successors:
            raise AssertionError(f"Trial {trial}: source digest chain forks at {source}")
        successors[source] = output
        written[f"A{writer + 1}"] = f"writer-{writer}"

    current = seed_digest
    while successors:
        if current not in successors:
            raise AssertionError(
                f"Trial {trial}: source digest chain does not start from the seed and link each commit"
            )
        current = successors.pop(current)
    if hashlib.sha256(final).hexdigest() != current:
        raise AssertionError(f"Trial {trial}: final workbook digest differs from the last publication")
    with zipfile.ZipFile(io.BytesIO(final)) as workbook:
        if workbook.testzip() is not None or "xl/workbook.xml" not in workbook.namelist():
            raise AssertionError(f"Trial {trial}: final workbook is invalid")
        actual = writer_cells(workbook)
    if actual != written:
        raise AssertionError(f"Trial {trial}: persisted writer cells {actual} differ from expected {written}")
    return statuses.count("PUBLISHED")


def writer_cells(workbook: zipfile.ZipFile) -> dict[str, str]:
    # The fixture has one worksheet. XSSF text may use the shared string table or inline text.
    worksheet = ET.fromstring(workbook.read("xl/worksheets/sheet1.xml"))
    shared = []
    if "xl/sharedStrings.xml" in workbook.namelist():
        strings = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
        shared = [text_runs(node) for node in strings.iter(SHEET + "si")]
    result = {}
    for cell in worksheet.iter(SHEET + "c"):
        address = cell.get("r")
        if address not in {"A1", "A2", "A3"}:
            continue
        if cell.get("t") == "s":
            index = int(cell.findtext(SHEET + "v"))
            if not 0 <= index < len(shared):
                raise AssertionError(f"Invalid shared string index {index} for {address}")
            result[address] = shared[index]
        elif cell.get("t") == "inlineStr":
            result[address] = text_runs(cell.find(SHEET + "is"))
        else:
            raise AssertionError(f"Writer cell {address} must contain text")
    return result


def text_runs(text: ET.Element) -> str:
    return "".join(node.text or "" for node in text.iter(SHEET + "t"))


def race(launcher: Path, trials: int, root: Path) -> None:
    root.mkdir(parents=True, exist_ok=True)
    destination = root / "source.xlsx"
    initial = write_json(root / "initial.json", request(None, 0))
    initial_grant = write_json(
        root / "initial-grant.json", grant({"type": "SAVE_AS", "path": str(destination), "ifExists": "REJECT"})
    )
    first = invoke(launcher, initial, initial_grant, root)
    if publication(first) != "PUBLISHED":
        raise AssertionError(f"Could not prepare the initial workbook: {first}")
    seed = destination.read_bytes()
    seed_digest = hashlib.sha256(seed).hexdigest()
    overwrite_grant = write_json(
        root / "overwrite-grant.json",
        grant({"type": "OVERWRITE_SOURCE", "expectedDestinationSha256": seed_digest}, destination),
    )
    requests = [write_json(root / f"writer-{index}.json", request(destination, index + 1)) for index in range(2)]
    for trial in range(trials):
        destination.write_bytes(seed)
        barrier = threading.Barrier(2)

        def run_one(path: Path) -> dict:
            barrier.wait()
            return invoke(launcher, path, overwrite_grant, root)

        with ThreadPoolExecutor(max_workers=2) as pool:
            responses = list(pool.map(run_one, requests))
        if verify_trial(trial, responses, seed_digest, destination.read_bytes()) != 1:
            raise AssertionError(f"Trial {trial}: two publications used the same approved destination digest")
        refusal = next(response for response in responses if publication(response) == "NOT_ATTEMPTED")
        code = refusal.get("problem", {}).get("code")
        if code not in {"DESTINATION_BUSY", "DESTINATION_PRECONDITION_FAILED"}:
            raise AssertionError(f"Trial {trial}: writer refused for an unexpected reason {code}")
        residues = [
            entry.name
            for entry in root.iterdir()
            if entry.name.startswith(".gridgrind-publish-") or entry.name.endswith(".gridgrind-lock")
        ]
        if residues:
            raise AssertionError(f"Trial {trial}: publication residue remains: {residues}")
    print(
        f"PASS: {trials} two-process overwrite races with exactly one publication and one refusal per pair, "
        "no lost updates, uncertainty or residue"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("launcher", type=Path, help="GridGrind executable or shadow JAR")
    parser.add_argument("--trials", type=int, default=50, help="Required pairs with one publish and one refusal")
    args = parser.parse_args()
    if args.trials < 1:
        parser.error("--trials must be positive")
    with tempfile.TemporaryDirectory(prefix="gridgrind-publication-race-") as temporary:
        scratch = Path(temporary).resolve()
        source = args.launcher.resolve()
        if source.suffix != ".jar":
            race(source, args.trials, scratch / "trials")
            return
        retained = scratch / source.name
        with source.open("rb") as artifact:
            expected = hashlib.file_digest(artifact, "sha256").hexdigest()
        shutil.copyfile(source, retained)
        with retained.open("rb") as artifact:
            if hashlib.file_digest(artifact, "sha256").hexdigest() != expected:
                raise AssertionError("The retained JAR differs from the selected qualification input.")
        print(f"Qualifying shadow JAR SHA-256 {expected}")
        try:
            race(retained, args.trials, scratch / "trials")
        finally:
            with retained.open("rb") as artifact:
                if hashlib.file_digest(artifact, "sha256").hexdigest() != expected:
                    raise AssertionError("The qualification JAR changed during the race run.")


if __name__ == "__main__":
    main()
