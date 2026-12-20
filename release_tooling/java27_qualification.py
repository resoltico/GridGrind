#!/usr/bin/env python3
"""Measure isolated Java 27 CLI processes against one pinned synthetic fixture set."""

import argparse
import copy
import hashlib
import json
import math
import os
import platform
import re
import shutil
import signal
import statistics
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FLAGS = [
    "-Xms64m",
    "-Xmx512m",
    "-XX:ActiveProcessorCount=2",
    "--illegal-native-access=deny",
    "--illegal-final-field-mutation=deny",
]
WORKLOADS = {
    "startup": (["version", "--format", "structured"], None),
    "static": (["doctor", "--request", "static.json"], None),
    "full": (["run", "--request", "full.json", "--grant", "full-grant.json"], "FULL_XSSF"),
    "event": (["run", "--request", "event.json", "--grant", "event-grant.json"], "EVENT_READ"),
    "stream": (["run", "--request", "stream.json", "--grant", "stream-grant.json"], "STREAMING_WRITE"),
}

SOURCE = "source.xlsx"
STREAM_OUTPUT = "stream.xlsx"
STREAM_PUBLICATION = {"type": "SAVE_AS", "path": STREAM_OUTPUT, "ifExists": "REJECT"}
FIXTURE_NAMES = {SOURCE, *(name for arguments, _ in WORKLOADS.values() for name in arguments if name.endswith(".json"))}


def checksum(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def write_json(path, value):
    path.write_text(json.dumps(value, indent=2, sort_keys=True) + "\n", encoding="utf-8")


def grant(operations, reads=(), publication=None):
    return {
        "protocolVersion": 2,
        "maxInputSnapshotBytes": 16 * 1024 * 1024,
        "readableResources": list(reads),
        "operationIds": operations,
        "targetAuthority": {"type": "WORKBOOK_WIDE"},
        "publicationAuthority": publication or {"type": "NONE"},
        "allowedSecretReferences": [],
        "acceptancePolicy": {"type": "MINIMUM_ONLY"},
    }


def prepare(root):
    root.mkdir()
    source = root / SOURCE
    shutil.copyfile(ROOT / "examples/task-starter-assets/workbook-ops-source.xlsx", source)
    for name, mode in (("full", "FULL_XSSF"), ("event", "EVENT_READ")):
        write_json(
            root / (name + ".json"),
            {
                "protocolVersion": 2,
                "source": {"type": "EXISTING", "path": SOURCE},
                "persistence": {"type": "NONE"},
                "execution": {"mode": {"type": mode}},
                "steps": [
                    {
                        "stepId": "summary",
                        "target": {"type": "WORKBOOK_CURRENT"},
                        "query": {"type": "GET_WORKBOOK_SUMMARY"},
                    }
                ],
            },
        )
        write_json(root / (name + "-grant.json"), grant(["GET_WORKBOOK_SUMMARY"], [{"type": "FILE", "path": SOURCE}]))
    stream = json.loads((ROOT / "examples/large-file-modes-request.json").read_text())
    stream["persistence"] = STREAM_PUBLICATION
    steps = [step for step in stream["steps"] if "action" in step]
    stream["steps"] = steps
    for row in range(1200):
        step = copy.deepcopy(steps[2])
        step["stepId"] = "synthetic-row-" + str(row)
        step["action"]["values"]["cells"][2]["value"] = row
        steps.append(step)
    write_json(root / "stream.json", stream)
    write_json(root / "stream-grant.json", grant(["ENSURE_SHEET", "APPEND_ROW"], publication=STREAM_PUBLICATION))
    write_json(
        root / "static.json",
        {"protocolVersion": 2, "source": {"type": "NEW"}, "persistence": {"type": "NONE"}, "steps": []},
    )
    write_json(root / "inputs.json", {path.name: checksum(path) for path in sorted(root.iterdir())})


def read_fixtures(fixtures):
    manifest = json.loads((fixtures / "inputs.json").read_text())
    if not isinstance(manifest, dict) or manifest.keys() != FIXTURE_NAMES:
        raise ValueError("Prepared input manifest must identify the benchmark fixtures")
    inputs = {}
    for name in sorted(FIXTURE_NAMES):
        path = fixtures / name
        if not path.is_file() or path.is_symlink():
            raise ValueError(f"Benchmark input must be a regular file: {name}")
        contents = path.read_bytes()
        if hashlib.sha256(contents).hexdigest() != manifest[name]:
            raise ValueError(f"Fixture bytes changed after preparation: {name}")
        inputs[name] = contents
    for workload in ("full", "event"):
        request = json.loads(inputs[f"{workload}.json"])
        authority = json.loads(inputs[f"{workload}-grant.json"])
        if (
            request["source"] != {"type": "EXISTING", "path": SOURCE}
            or request["persistence"] != {"type": "NONE"}
            or authority["readableResources"] != [{"type": "FILE", "path": SOURCE}]
            or authority["publicationAuthority"] != {"type": "NONE"}
        ):
            raise ValueError(f"Recreate the fixtures with prepare: {workload} requires the staged workbook")
    stream = json.loads(inputs["stream.json"])
    authority = json.loads(inputs["stream-grant.json"])
    if (
        stream["source"] != {"type": "NEW"}
        or stream["persistence"] != STREAM_PUBLICATION
        or authority["publicationAuthority"] != STREAM_PUBLICATION
    ):
        raise ValueError("Recreate the fixtures with prepare: streaming requires a private create-only output")
    return manifest, inputs


def portable_evidence(value, root):
    """Express trial-relative paths independently of the temporary directory name."""
    if isinstance(value, dict):
        return {key: portable_evidence(item, root) for key, item in value.items()}
    if isinstance(value, list):
        return [portable_evidence(item, root) for item in value]
    if isinstance(value, str) and value.startswith(root + "/"):
        return "<trial>/" + value[len(root) + 1 :]
    return value


class StopRequested(Exception):
    """Stop measurement and unwind its owned resources before leaving."""


class Termination:
    def __init__(self):
        self.signum = None

    def request(self, signum, _frame):
        # Defer unwinding so a signal during Popen or workspace creation cannot lose ownership.
        if self.signum is None:
            self.signum = signum

    def check(self):
        if self.signum is not None:
            raise StopRequested()


def signal_group(process, signum):
    try:
        os.killpg(process.pid, signum)
    except ProcessLookupError:
        pass


def stop_process(process):
    # BSD and GNU time ignore SIGINT while waiting, so they can still reap the JVM.
    signal_group(process, signal.SIGINT)
    try:
        process.communicate(timeout=2)
    except subprocess.TimeoutExpired:
        signal_group(process, signal.SIGKILL)
        process.communicate()


def run_process(command, root, env, termination):
    termination.check()
    with subprocess.Popen(
        command, cwd=root, env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, start_new_session=True
    ) as process:
        deadline = time.monotonic() + 90
        try:
            while True:
                termination.check()
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    raise subprocess.TimeoutExpired(command, 90)
                try:
                    stdout, stderr = process.communicate(timeout=min(remaining, 0.25))
                    break
                except subprocess.TimeoutExpired as elapsed:
                    if time.monotonic() >= deadline:
                        raise subprocess.TimeoutExpired(
                            command, 90, output=elapsed.output, stderr=elapsed.stderr
                        ) from None
        except BaseException:
            stop_process(process)
            raise
    termination.check()
    return subprocess.CompletedProcess(command, process.returncode, stdout, stderr)


def freeze_jars(jars, directory):
    copies = {}
    for jar in jars.values():
        if jar in copies:
            continue
        target = directory / str(len(copies)) / jar.name
        target.parent.mkdir()
        shutil.copyfile(jar, target)
        target.chmod(0o444)
        copies[jar] = target
    return {label: copies[jar] for label, jar in jars.items()}


def artifact_identity(path):
    def fingerprint():
        attributes = path.stat()
        return (
            attributes.st_dev,
            attributes.st_ino,
            attributes.st_size,
            attributes.st_mtime_ns,
            attributes.st_ctime_ns,
        )

    before = fingerprint()
    digest = checksum(path)
    if fingerprint() != before:
        raise ValueError(f"Artifact changed while reading it: {path}")
    return digest, before


def run_trial(workload, inputs, output, java, jar, vm_args, env, termination, timing=False):
    with tempfile.TemporaryDirectory(prefix="trial-", dir=output) as directory:
        root = Path(directory)
        for name, contents in inputs.items():
            (root / name).write_bytes(contents)
        return run(workload, root, java, jar, vm_args, env, termination, timing)


def run(workload, root, java, jar, vm_args, env, termination, timing=False):
    arguments, backend = WORKLOADS[workload]
    command = [str(java), *FLAGS, *vm_args, "-jar", str(jar), *arguments]
    if timing:
        command = ["/usr/bin/time", "-l" if platform.system() == "Darwin" else "-v", *command]
    start = time.monotonic_ns()
    result = run_process(command, root, env, termination)
    elapsed = (time.monotonic_ns() - start) / 1e6
    result.check_returncode()
    output = result.stdout
    aot_frames = []
    if "-XX:AOTMode=required" in vm_args:
        # Count AOT startup output before checking the application payload. Such frames
        # violate the standalone stdout contract and disqualify an otherwise faster cache.
        frames = output.splitlines(keepends=True)
        while frames and re.match(rb"^\[\d+\.\d+s\]\[error\]\[aot\] ", frames[0]):
            aot_frames.append(frames.pop(0).decode().rstrip())
        output = b"".join(frames)
    payload = json.loads(output)
    if backend:
        if (
            payload["status"] != "SUCCEEDED"
            or payload["evidence"]["admission"]["executionStrategy"]["backend"] != backend
        ):
            raise ValueError(f"Unexpected execution outcome for {workload}")
    elif workload == "static" and not payload["valid"]:
        raise ValueError("Static doctor refused the synthetic fixture")
    elif workload == "startup":
        # The compared build versions can differ without altering the startup operation.
        payload = {"fields": sorted(payload)}
    normalized = portable_evidence(payload, str(root))
    payload_sha = hashlib.sha256(json.dumps(normalized, sort_keys=True).encode()).hexdigest()
    workbook = None
    if workload == "stream":
        with zipfile.ZipFile(root / STREAM_OUTPUT) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml")
            if sheet.count(b"<row ") != 1203:
                raise ValueError("Streaming workbook does not contain 1203 rows")
            workbook = {name: hashlib.sha256(archive.read(name)).hexdigest() for name in sorted(archive.namelist())}
    row = {
        "elapsedMs": elapsed,
        "backend": backend,
        "responseSha256": payload_sha,
        "workbookParts": workbook,
        "aotStdoutFrames": aot_frames,
    }
    if timing:
        report = result.stderr.decode()
        if platform.system() == "Darwin":
            row["peakRssBytes"] = int(re.search(r"(\d+)\s+maximum resident set size", report)[1])
        else:
            row["peakRssBytes"] = int(re.search(r"Maximum resident set size \(kbytes\):\s+(\d+)", report)[1]) * 1024
    return row


def measure(options, termination=None):
    termination = termination or Termination()
    fixtures, output = options.fixtures.resolve(), options.output.resolve()
    if output.is_relative_to(fixtures):
        raise ValueError("Use a report directory outside the prepared inputs")
    manifest, inputs = read_fixtures(fixtures)
    jars = {label: jar.resolve() for label, jar in options.jars}
    labels = list(jars)
    cache = options.cache.resolve() if options.cache else None
    if cache is not None and (len(labels) < 2 or jars[labels[-2]] != jars[labels[-1]]):
        raise ValueError("The last two labels must select the identical JAR for the AOT comparison")

    termination.check()
    output.mkdir()
    home = output / "home"
    home.mkdir()
    env = {
        "PATH": "/usr/bin:/bin",
        "HOME": str(home),
        "TMPDIR": str(home),
        "TZ": "UTC",
        "LANG": "en_US.UTF-8",
        "SOURCE_DATE_EPOCH": "1700000000",
    }
    java = options.java.resolve()
    vm_args = {label: ["-XX:AOTMode=off"] for label in labels}
    if cache is not None:
        vm_args[labels[-1]] = ["-XX:AOTMode=required", "-XX:AOTCache=" + str(cache)]

    with tempfile.TemporaryDirectory(prefix="artifacts-", dir=output) as directory:
        # HotSpot checks the recorded application path when loading an existing cache.
        if cache is None:
            jars = freeze_jars(jars, Path(directory))
        identities = {path: artifact_identity(path) for path in set(jars.values())}
        if cache is not None:
            identities[cache] = artifact_identity(cache)
        version = run_process([str(java), "-version"], output, env, termination)
        version.check_returncode()
        trials = {label: {name: [] for name in WORKLOADS} for label in labels}

        def trial(name, label, arguments, timing=False):
            jar = jars[label]
            watched = []
            if cache is not None:
                watched = [jar, cache] if label == labels[-1] else [jar]
            for path in watched:
                if artifact_identity(path) != identities[path]:
                    raise ValueError(f"AOT comparison input changed: {path}")
            row = run_trial(name, inputs, output, java, jar, arguments, env, termination, timing)
            for path in watched:
                if artifact_identity(path) != identities[path]:
                    raise ValueError(f"AOT comparison input changed: {path}")
            return row

        for name in WORKLOADS:
            for index in range(options.repeats):
                offset = index % len(labels)
                for label in labels[offset:] + labels[:offset]:
                    trials[label][name].append(trial(name, label, vm_args[label], timing=True))
            for label in labels:
                # Take GC/heap samples separately from the elapsed trials.
                log = output / f"{label}-{name}-gc.log"
                trial(name, label, [*vm_args[label], "-Xlog:gc*,gc+heap=info:file=" + str(log)])
    reference = trials[labels[0]]
    summary = {}
    for label, workloads in trials.items():
        summary[label] = {}
        for name, rows in workloads.items():
            first = reference[name][0]
            if any(
                row["responseSha256"] != first["responseSha256"] or row["workbookParts"] != first["workbookParts"]
                for row in rows
            ):
                raise ValueError(f"Semantic evidence differed for {label}/{name}")
            times = sorted(row["elapsedMs"] for row in rows)
            summary[label][name] = {
                "medianMs": statistics.median(times),
                "p95Ms": times[math.ceil(0.95 * len(times)) - 1],
                "medianPeakRssBytes": statistics.median(row["peakRssBytes"] for row in rows),
                "backend": first["backend"],
            }
    report = {
        "java": version.stderr.decode(),
        "platform": platform.platform(),
        "flags": FLAGS,
        "variantFlags": vm_args,
        "repeatCount": options.repeats,
        "inputs": manifest,
        "jars": {label: identities[path][0] for label, path in jars.items()},
        "summary": summary,
        "trials": trials,
    }
    if cache is not None:
        report["aotCache"] = {"path": str(cache), "sha256": identities[cache][0]}
    termination.check()
    write_json(output / "measurement.json", report)


def measure_cli(options):
    termination = Termination()
    handlers = {sig: signal.signal(sig, termination.request) for sig in (signal.SIGINT, signal.SIGTERM)}
    try:
        measure(options, termination)
    except StopRequested:
        pass
    finally:
        for sig, previous in handlers.items():
            signal.signal(sig, previous)
        if termination.signum is not None:
            # Preserve the signal exit status after normal cleanup.
            signal.signal(termination.signum, signal.SIG_DFL)
            os.kill(os.getpid(), termination.signum)
            # A container's PID 1 can ignore signals with default dispositions.
            raise SystemExit(128 + termination.signum)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="operation", required=True)
    fixtures = commands.add_parser("prepare")
    fixtures.add_argument("fixtures", type=Path)
    measurement = commands.add_parser("measure")
    measurement.add_argument("fixtures", type=Path)
    measurement.add_argument("output", type=Path)
    measurement.add_argument("java", type=Path)
    measurement.add_argument("--jar", dest="jars", nargs=2, metavar=("LABEL", "JAR"), action="append", required=True)
    measurement.add_argument("--repeats", type=int, default=20)
    measurement.add_argument("--cache", type=Path)
    options = parser.parse_args()
    if options.operation == "prepare":
        prepare(options.fixtures.resolve())
    else:
        if options.repeats < 1:
            parser.error("trial count must be positive")
        options.jars = [(name, Path(path)) for name, path in options.jars]
        if len(dict(options.jars)) != len(options.jars):
            parser.error("JAR labels must be unique")
        if any(not re.fullmatch(r"[A-Za-z0-9._-]+", name) for name, _ in options.jars):
            parser.error("JAR labels must contain only letters, digits, periods, underscores or hyphens")
        measure_cli(options)


if __name__ == "__main__":
    main()
