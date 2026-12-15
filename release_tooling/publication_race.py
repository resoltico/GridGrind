"""Check that independent GridGrind processes cannot publish the same stale workbook view."""

import argparse
import json
import os
import subprocess
import tempfile
import threading
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

OPERATIONS = ["ENSURE_SHEET", "SET_CELL"]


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
        "protocolVersion": 1,
        "source": {"type": "EXISTING", "path": str(source)} if source else {"type": "NEW"},
        "persistence": {
            "type": "OVERWRITE",
            "security": {"encryption": {"type": "NONE"}, "signature": {"type": "NONE"}},
        }
        if source
        else {"type": "SAVE_AS", "path": "source.xlsx", "ifExists": "REPLACE"},
        "steps": steps,
    }


def write_json(path: Path, document: dict) -> Path:
    path.write_text(json.dumps(document, ensure_ascii=False), encoding="utf-8")
    return path


def publication(response: dict) -> str:
    return (response.get("persistence") or {}).get("publication", {}).get("status", "MISSING")


def race(launcher: Path, trials: int, root: Path) -> None:
    root.mkdir(parents=True, exist_ok=True)
    destination = root / "source.xlsx"
    initial = write_json(root / "initial.json", request(None, 0))
    initial_grant = write_json(
        root / "initial-grant.json", grant({"type": "SAVE_AS", "path": str(destination), "ifExists": "REPLACE"})
    )
    first = invoke(launcher, initial, initial_grant, root)
    if publication(first) != "PUBLISHED":
        raise AssertionError(f"Could not prepare the initial workbook: {first}")
    seed = destination.read_bytes()
    overwrite_grant = write_json(root / "overwrite-grant.json", grant({"type": "OVERWRITE_SOURCE"}, destination))
    requests = [write_json(root / f"writer-{index}.json", request(destination, index + 1)) for index in range(2)]
    for trial in range(trials):
        destination.write_bytes(seed)
        barrier = threading.Barrier(2)

        def run_one(path: Path) -> dict:
            barrier.wait()
            return invoke(launcher, path, overwrite_grant, root)

        with ThreadPoolExecutor(max_workers=2) as pool:
            responses = list(pool.map(run_one, requests))
        statuses = sorted(publication(response) for response in responses)
        if statuses != ["NOT_ATTEMPTED", "PUBLISHED"]:
            raise AssertionError(f"Trial {trial}: expected one publish and one refusal, got {statuses}")
        with zipfile.ZipFile(destination) as workbook:
            if workbook.testzip() is not None or "xl/workbook.xml" not in workbook.namelist():
                raise AssertionError(f"Trial {trial}: final workbook is invalid")
        residues = [
            entry.name
            for entry in root.iterdir()
            if entry.name.startswith(".gridgrind-publish-") or entry.name.endswith(".gridgrind-lock")
        ]
        if residues:
            raise AssertionError(f"Trial {trial}: publication residue remains: {residues}")
    print(f"PASS: {trials} two-process overwrite races, no lost updates, uncertainty or residue")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("launcher", type=Path, help="GridGrind executable or shadow JAR")
    parser.add_argument("--trials", type=int, default=50)
    args = parser.parse_args()
    if args.trials < 1:
        parser.error("--trials must be positive")
    with tempfile.TemporaryDirectory(prefix="gridgrind-publication-race-") as temporary:
        race(args.launcher.resolve(), args.trials, Path(temporary).resolve())


if __name__ == "__main__":
    main()
