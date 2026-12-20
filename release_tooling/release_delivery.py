#!/usr/bin/env python3
"""Prepare and inspect immutable delivery files before any Actions candidate upload."""

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import tarfile
import traceback
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from release_tooling import github_release
from release_tooling.release_candidate import (
    LINUX_STAGE,
    CandidateError,
    Github,
    canonical,
    identity,
    inventory,
    load_delivery,
    read_json,
    relative,
    require,
    sha_bytes,
    sha_file,
    validate_checks,
    write_json,
)
from release_tooling.release_oci import (
    check_sbom,
    command,
    inspect,
    load_for_testing,
    properties,
    source_payload,
    unpack,
)
from release_tooling.release_sources import (
    create_archive,
    exported_source_rows,
    git,
    source_projection,
    working_input_hashes,
)
from release_tooling.stage_container import CORRESPONDING_INPUTS, input_hashes, stage_context, verify_context

WORK = Path("build/release-work")
DELIVERY = Path("build/release-candidate")
PREFIX = "META-INF/gridgrind/native-provider/"
RUNTIME_TEST_RESULTS = Path("cli/build/test-results/containerTest")
DEVCONTAINER_TEST_RESULTS = Path("cli/build/test-results/devcontainerTest")

DETERMINISTIC_LANES = (
    "build/test-results/fuzzReplay",
    "core/build/test-results/test",
    "json/build/test-results/test",
    "engine/build/test-results/test",
    "engine/build/test-results/parityTest",
    "engine/build/test-results/publicNativeTest",
    "engine/build/test-results/publicNativeLifetimeTest",
    "cli/build/test-results/test",
    "cli/build/test-results/documentationTest",
    "architecture-tests/build/test-results/test",
    "architecture-tests/build/test-results/architectureTest",
    "gradle/build-logic/build/test-results/test",
)
FUZZ_HARNESS = "protocol-request"
FUZZ_MAX_TRIALS = 1000
MUTATION_CLASS = "dev.erst.gridgrind.core.vocabulary.RgbHex"
MUTATION_TEST = MUTATION_CLASS + "Test"
MUTATION_MUTATOR = "NEGATE_CONDITIONALS"
MAX_EVIDENCE_FILE = 16 * 1024**2


def begin(version, source):
    require(
        not WORK.parent.is_symlink()
        and not os.path.lexists(WORK)
        and not os.path.lexists(DELIVERY)
        and all(
            not os.path.lexists(lane)
            for lane in (*DETERMINISTIC_LANES, RUNTIME_TEST_RESULTS, DEVCONTAINER_TEST_RESULTS)
        ),
        "Release verification requires new staging and test-result paths",
    )
    repo = os.environ["GITHUB_REPOSITORY"]
    token = os.environ["GH_TOKEN"]
    api = Github(repo, token)
    require(
        os.environ["GITHUB_EVENT_NAME"] == "workflow_dispatch" and os.environ["GITHUB_REF"] == "refs/heads/main",
        "Release controls run only by dispatch on main",
    )
    workflow_commit = os.environ["RELEASE_WORKFLOW_COMMIT"]
    require(
        source == workflow_commit == git("rev-parse", "HEAD").decode().strip(),
        "Checkout/source/workflow commit mismatch",
    )
    require(not git("status", "--porcelain", "--untracked-files=all").strip(), "Release checkout must start clean")
    branch = api.get("/branches/main")
    require(
        branch.get("protected") is True and branch.get("commit", {}).get("sha") == source,
        "Exact protected main commit required",
    )
    wf = api.get("/actions/workflows/release.yml")
    value = identity(
        {
            "repository": repo,
            "version": version,
            "sourceCommit": source,
            "epoch": int(git("show", "-s", "--format=%ct", source).decode().strip()),
            "workflowId": wf["id"],
            "workflowPath": wf["path"],
            "workflowCommit": workflow_commit,
            "runId": int(os.environ["GITHUB_RUN_ID"]),
            "runAttempt": int(os.environ["GITHUB_RUN_ATTEMPT"]),
        }
    )
    api.validate_run(value, False)
    try:
        api.get("/git/ref/tags/v" + version)
    except github_release.ApiError as error:
        require(error.status == 404, "Tag preflight failed")
    else:
        raise CandidateError(
            "Preparation requires an untagged version; inspect/resume an existing reviewed publication"
        )
    publication = github_release.Publication(api.api, repo, version, source, "", ())
    require(
        publication.release() is None, "Existing release/draft must be inspected instead of preparing another candidate"
    )
    WORK.mkdir(parents=True)
    write_json(WORK / "identity.json", value)
    # The exact property is checked again at seal. Refuse unsupported export
    # policy/representations before paying for the complete versioned graph.
    projection = source_projection(source)
    exported_source_rows(projection)
    working_input_hashes(source, projection)
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf-8") as output:
            for key, item in {
                "version": version,
                "commit": source,
                "epoch": value["epoch"],
                "image": "ghcr.io/" + repo.split("/")[0].lower() + "/gridgrind",
            }.items():
                output.write(str(key) + "=" + str(item) + "\n")
    return value


def run_logged(args, name):
    path = WORK / name
    require(not path.exists(), "Refusing to overwrite check evidence")
    with path.open("xb") as log:
        result = subprocess.run(args, stdout=log, stderr=subprocess.STDOUT, timeout=5400)
    require(result.returncode == 0, "Artifact command failed; retain evidence and do not upload a candidate: " + name)


def xml_counts(root):
    files = sorted(Path(root).glob("TEST-*.xml"))
    require(files, "Required test lane produced no XML: " + str(root))
    return test_report_counts((str(file), evidence_bytes(file)) for file in files)


def verify_deterministic_reports():
    for lane in DETERMINISTIC_LANES:
        xml_counts(lane)


def evidence_bytes(file):
    require(
        file.is_file() and not file.is_symlink() and 0 < file.stat().st_size <= MAX_EVIDENCE_FILE,
        "Missing or oversized check evidence: " + str(file),
    )
    return file.read_bytes()


def parse_report(data, name):
    try:
        return ET.fromstring(data)
    except ET.ParseError as error:
        raise CandidateError("Malformed result XML: " + name) from error


def test_report_counts(reports):
    row = {"tests": 0, "failures": 0, "errors": 0, "skipped": 0}
    names = set()
    for name, data in reports:
        require(name not in names, "Duplicate portable test report: " + name)
        names.add(name)
        tree = parse_report(data, name)
        cases = tree.findall("testcase")
        require(
            tree.tag == "testsuite"
            and cases
            and tree.get("tests") == str(len(cases))
            and all(tree.get(key) == "0" for key in ("failures", "errors", "skipped"))
            and all(
                case.get("name")
                and case.get("classname")
                and all(case.find(status) is None for status in ("failure", "error", "skipped"))
                for case in cases
            ),
            "Empty/failed/skipped or malformed portable test lane: " + str(Path(name).parent),
        )
        row["tests"] += len(cases)
    require(row["tests"] > 0, "Required test lane produced no test cases")
    return row


def fuzz_seed_count():
    return sum(
        path.is_file()
        for path in (Path(__file__).resolve().parents[1] / "src/fuzz/resources/seeds" / FUZZ_HARNESS).iterdir()
    )


def verify_fuzz_log(path, expected_seeds, max_trials):
    log = evidence_bytes(path).decode("utf-8")
    matches = re.findall(
        r"^JQF completed (\d+) trials; seeds executed=(\d+)/(\d+); product coverage probes=(\d+)$", log, re.MULTILINE
    )
    require(
        len(matches) == 1
        and log.splitlines().count(f"Active JQF harness: {FUZZ_HARNESS}") == 1
        and log.splitlines().count("> Task :fuzz") == 1
        and re.search(r"^Active JQF JVM: 27(?:[.+][^\s]+)? \([^)]+\)$", log, re.MULTILINE)
        and re.search(r"^Verified JQF instrumentation: .+$", log, re.MULTILINE)
        and re.search(r"^\[INFO\] Instrumenting: dev/erst/gridgrind/(?:core|engine|json)/", log, re.MULTILINE)
        and re.search(r"^BUILD SUCCESSFUL in .+$", log, re.MULTILINE)
        and not re.search(r"JQF stopped after|BUILD FAILED|\[WARNING\] Could not instrument ", log),
        "Missing unique successful active fuzz execution",
    )
    trials, ran, seeds, probes = map(int, matches[0])
    require(
        0 < expected_seeds == seeds == ran < trials <= max_trials and probes > 0,
        "Active fuzz must execute the full seed corpus and additional instrumented trials",
    )
    return trials


def verify_mutations_xml(path):
    tree = parse_report(evidence_bytes(path), path.name)
    rows = list(tree)
    require(tree.tag == "mutations" and rows, "Bounded mutation control has no mutation results")
    for row in rows:
        require(
            row.tag == "mutation"
            and row.get("status") == "KILLED"
            and row.get("detected") == "true"
            and re.fullmatch(r"[1-9][0-9]*", row.get("numberOfTestsRun", ""))
            and row.findtext("mutatedClass") == MUTATION_CLASS
            and row.findtext("mutator") == "org.pitest.mutationtest.engine.gregor.mutators.NegateConditionalsMutator"
            and (row.findtext("killingTest") or "").startswith(MUTATION_TEST + "."),
            "Bounded mutation result does not witness the selected class, mutator and killing test",
        )
    return len(rows)


def verify_control_log(path):
    log = evidence_bytes(path).decode("utf-8")
    matches = re.findall(r"^Ran ([1-9][0-9]*) tests? in [0-9.]+s$", log, re.MULTILINE)
    passed = re.findall(r"^(test_[^\n]+? \([^\n]+\)) \.\.\. ok$", log, re.MULTILINE)
    require(
        len(matches) == 1 and len(passed) == len(set(passed)) == int(matches[0]) and re.search(r"\nOK\s*\Z", log),
        "Release-control tests did not execute successfully without skips",
    )
    return int(matches[0])


def release_control_tests(stream=None):
    suite = unittest.defaultTestLoader.discover("release_tooling/tests")
    result = unittest.TextTestRunner(stream=stream, verbosity=2).run(suite)
    return result.wasSuccessful() and result.testsRun > 0 and not result.skipped


def exercise(phase, version):
    gradle = ["./gradlew", "--no-build-cache", "--no-configuration-cache", f"-Pversion={version}"]
    if phase == "fuzz":
        run_logged(
            [*gradle, "fuzz", f"-Pharness={FUZZ_HARNESS}", "-PfuzzSeconds=10", f"-PfuzzRuns={FUZZ_MAX_TRIALS}"],
            "active-fuzz.log",
        )
        verify_fuzz_log(WORK / "active-fuzz.log", fuzz_seed_count(), FUZZ_MAX_TRIALS)
    else:
        report = Path("core/build/reports/pitest/mutations.xml")
        require(not os.path.lexists(report), "Bounded mutation requires an absent report before execution")
        run_logged(
            [
                *gradle,
                ":core:pitest",
                "--rerun",
                "--max-workers=1",
                f"-PmutationClasses={MUTATION_CLASS}",
                f"-PmutationTests={MUTATION_TEST}",
                f"-PmutationMutators={MUTATION_MUTATOR}",
            ],
            "bounded-pit.log",
        )
        verify_mutations_xml(report)


def verify_retained_test_reports(path, lanes=None):
    require(
        path.is_file() and not path.is_symlink() and 0 < path.stat().st_size <= 64 * 1024**2,
        "Missing or oversized portable test archive: " + path.name,
    )
    discovered = set()
    with tarfile.open(path, "r:gz") as archive:

        def records():
            total = 0
            for entry in archive:
                total += entry.size
                relative(entry.name)
                name = Path(entry.name)
                lane = name.parent.as_posix()
                require(
                    entry.isfile()
                    and name.name.startswith("TEST-")
                    and name.suffix == ".xml"
                    and 0 < entry.size <= MAX_EVIDENCE_FILE
                    and total <= 64 * 1024**2
                    and (lane in lanes if lanes else lane == "."),
                    "Unexpected portable test archive entry: " + entry.name,
                )
                discovered.add(lane)
                with archive.extractfile(entry) as stream:
                    yield entry.name, stream.read()

        counts = test_report_counts(records())
    require(lanes is None or discovered == set(lanes), "Missing required deterministic test lanes")
    return counts["tests"]


def verify_retained_execution(delivery, checks):
    evidence = delivery / "evidence"
    observed = {
        "deterministic": verify_retained_test_reports(evidence / "deterministic-results.tar.gz", DETERMINISTIC_LANES),
        "active-fuzz": verify_fuzz_log(evidence / "active-fuzz.log", fuzz_seed_count(), FUZZ_MAX_TRIALS),
        "bounded-pit": verify_mutations_xml(evidence / "mutations.xml"),
    }
    for lane in ("runtime-amd64", "runtime-arm64", "devcontainer"):
        observed[lane] = verify_retained_test_reports(evidence / (lane + "-results.tar.gz"))
    for row in checks["suites"]:
        if row["id"] in observed:
            require(row["tests"] == observed[row["id"]], "Retained test count differs for " + row["id"])
    verify_control_log(evidence / "control-tests.log")


def copy_file(source, target):
    source, target = Path(source), Path(target)
    require(source.is_file() and not source.is_symlink() and not target.exists(), "Invalid or occupied delivery file")
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(source, target)


def legal_names(names):
    require(
        isinstance(names, list)
        and names
        and len(names) == len(set(names))
        and all(isinstance(n, str) and re.fullmatch(r"[A-Za-z0-9._-]+", n) for n in names),
        "Invalid legal inventory",
    )
    return names


def verify_capsule_sources(archive, rows):
    require(isinstance(rows, list) and rows, "Empty capsule source provenance")
    seen = set()
    for row in rows:
        role = row["component"]
        require(role in ("poi", "poi-ooxml", "helper"), "Unknown capsule source role")
        name = row.get("compiledSourcePath", row["sourcePath"])
        require(
            isinstance(name, str) and not name.startswith("/") and ".." not in name.split("/"),
            "Invalid capsule source path",
        )
        path = PREFIX + "sources/modified/" + role + "/" + name
        require(path not in seen, "Duplicate capsule source provenance")
        seen.add(path)
        expected = row["sha256"] if role == "helper" else row["modifiedSourceSha256"]
        require(
            isinstance(expected, str) and re.fullmatch(r"[0-9a-f]{64}", expected),
            "Capsule source requires raw64 SHA256",
        )
        require(hashlib.sha256(archive.read(path)).hexdigest() == expected, "Capsule source mismatch")
        if "patchPath" in row:
            require(role != "helper", "Helper must not impersonate a patched upstream source")
            patch = archive.read(PREFIX + "sources/" + row["patchPath"])
            require(hashlib.sha256(patch).hexdigest() == row["patchSha256"], "Capsule patch mismatch")
    return len(seen)


def inspect_container_sources(assets, version, manifest):
    """Independently hash delivered material, not just the collector's plan."""
    require(manifest.get("version") == version, "Container source version differs")
    expected = {}
    for row in manifest["sources"]:
        for name, facts in row["files"].items():
            path = relative("ubuntu/" + row["package"] + "/" + row["version"] + "/" + name)
            expected[path] = facts
    rows = manifest["gridgrindBuildSources"]
    require(
        len(rows) == len(CORRESPONDING_INPUTS) and {row["sourcePath"] for row in rows} == set(CORRESPONDING_INPUTS),
        "Container recipe/legal source set differs",
    )
    for row in rows:
        relative(row["sourcePath"])
        relative(row["archivePath"])
        require(
            sha_file(row["sourcePath"]) == "sha256:" + row["sha256"],
            "Container recipe/legal source differs from current commit",
        )
        expected[row["archivePath"]] = {"sha256": row["sha256"], "size": row["size"]}
    expected[relative(manifest["vendorSourceArchive"])] = {"sha256": manifest["vendorSourceSha256"]}
    expected[relative(manifest["vendorBuildArchive"])] = {"sha256": manifest["vendorBuildSha256"]}
    for row in manifest["vendorMetadata"]:
        expected[relative(row["path"])] = {"sha256": row["sha256"]}
    external = assets / ("gridgrind-container-sources-" + version + ".manifest.json")
    expected["manifest.json"] = {"sha256": sha_file(external)[7:], "size": external.stat().st_size}
    seen = set()
    names = set()
    prefix = "gridgrind-container-sources-" + version + "/"
    archive = assets / ("gridgrind-container-sources-" + version + ".tar.gz")
    with tarfile.open(archive) as tar:
        for entry in tar:
            require(entry.isdir() or entry.isfile(), "Container source archive contains links/devices")
            relative(entry.name.rstrip("/"))
            require(entry.name not in names, "Duplicate container source entry")
            names.add(entry.name)
            if entry.isdir():
                continue
            require(entry.name.startswith(prefix), "Container source archive prefix differs")
            name = relative(entry.name[len(prefix) :])
            if name not in expected:
                continue
            stream = tar.extractfile(entry)
            h = hashlib.sha256()
            size = 0
            for block in iter(lambda: stream.read(1024 * 1024), b""):
                size += len(block)
                h.update(block)
            facts = expected[name]
            require(
                h.hexdigest() == facts["sha256"] and ("size" not in facts or size == facts["size"]),
                "Delivered container source payload hash/size mismatch",
            )
            seen.add(name)
    require(seen == set(expected), "Delivered container source material incomplete")
    expected_sums = (
        sha_file(archive)[7:] + "  " + archive.name + "\n" + sha_file(external)[7:] + "  " + external.name + "\n"
    )
    require(
        (assets / ("gridgrind-container-sources-" + version + ".sha256")).read_text() == expected_sums,
        "Container source checksums differ",
    )
    return {"verifiedPayloads": len(seen), "sourceTuples": len(manifest["sources"])}


def delivery_class_major(gradle_properties):
    settings = re.findall(r"^gridgrindJavaTargetVersion=(\d+)$", gradle_properties.read_text(), re.MULTILINE)
    require(len(settings) == 1, "Expected one GridGrind Java target in gradle.properties")
    # JVMS §4.1: Java SE N (N >= 5) uses major version N + 44.
    return int(settings[0]) + 44


def verify_class_header(data, name, expected_major):
    require(len(data) >= 10 and data[:4] == b"\xca\xfe\xba\xbe", "Invalid class header: " + name)
    require(int.from_bytes(data[6:8], "big") == expected_major, "Class bytecode target differs: " + name)
    require(data[4:6] == b"\x00\x00", "Nonzero class-file minor (including preview): " + name)


def verify_launcher_archives(assets, version, jar_sha, legal=()):
    for suffix in ("zip", "tar"):
        path = assets / ("gridgrind-" + version + "." + suffix)
        wanted = "gridgrind-" + version + "/"
        if suffix == "zip":
            with zipfile.ZipFile(path) as archive:
                jars = [
                    item
                    for item in archive.infolist()
                    if item.filename.startswith(wanted + "lib/") and item.filename.endswith(".jar")
                ]
                require(
                    len(jars) == 1 and 0 < jars[0].file_size <= 1024**3,
                    "Launcher ZIP JAR missing, duplicated or oversized",
                )
                with archive.open(jars[0]) as stream:
                    require(
                        "sha256:" + hashlib.file_digest(stream, "sha256").hexdigest() == jar_sha,
                        "Launcher ZIP JAR mismatch",
                    )
                for name in legal:
                    require(archive.read(wanted + name) == Path(name).read_bytes(), "Launcher ZIP legal mismatch")
        else:
            with tarfile.open(path) as archive:
                members = archive.getmembers()
                jars = [
                    m for m in members if m.isfile() and m.name.startswith(wanted + "lib/") and m.name.endswith(".jar")
                ]
                require(
                    len(jars) == 1 and 0 < jars[0].size <= 1024**3, "Launcher TAR JAR missing, duplicated or oversized"
                )
                with archive.extractfile(jars[0]) as stream:
                    require(
                        "sha256:" + hashlib.file_digest(stream, "sha256").hexdigest() == jar_sha,
                        "Launcher TAR JAR mismatch",
                    )
                for name in legal:
                    require(
                        archive.extractfile(wanted + name).read() == Path(name).read_bytes(),
                        "Launcher TAR legal mismatch",
                    )


def inspect_content(jar, components, version, assets, legal_files):
    legal = legal_names(legal_files)
    stock_count = 0
    expected_major = delivery_class_major(Path("gradle.properties"))
    with zipfile.ZipFile(jar) as z:
        names = z.namelist()
        require(len(names) == len(set(names)), "Duplicate JAR entries")
        for name in legal:
            require(z.read("META-INF/" + name) == Path(name).read_bytes(), "JAR legal bytes differ")
        manifest = json.loads(z.read(PREFIX + "manifest.json"))
        recipe = z.read(PREFIX + "repairs.json")
        require(hashlib.sha256(recipe).hexdigest() == manifest["recipeManifestSha256"], "Capsule recipe hash mismatch")
        require(
            manifest["component"] == {"group": "dev.erst.gridgrind", "artifact": "native-provider", "version": version},
            "Capsule own identity mismatch",
        )
        classes = manifest["classes"]
        require(isinstance(classes, dict) and classes, "Empty capsule repair list")
        required = z.read(PREFIX + "required-classes.list").decode().splitlines()
        require(
            set(required) == {n.removesuffix(".class").replace("/", ".") for n in classes},
            "Required repair list mismatch",
        )
        for name, expected in classes.items():
            require(name.startswith("org/apache/poi/") and ".." not in name.split("/"), "Invalid repair path")
            entry = PREFIX + "classes/" + name
            require(entry in names, "Missing capsule class: " + name)
            data = z.read(entry)
            require(hashlib.sha256(data).hexdigest() == expected, "Capsule class hash mismatch")
            verify_class_header(data, entry, expected_major)
        actual_repairs = {
            n[len(PREFIX + "classes/") :] for n in names if n.startswith(PREFIX + "classes/") and n.endswith(".class")
        }
        require(actual_repairs == set(classes), "Extra/missing repair bytes")
        verify_capsule_sources(z, manifest["sources"])
        for name in ("LICENSE-APACHE-2.0", "LICENSE-AGPL-3.0-only", "NOTICE"):
            require(z.read(PREFIX + name).strip(), "Missing capsule legal material")
        props = z.read("META-INF/maven/dev.erst.gridgrind/native-provider/pom.properties").decode()
        require(
            "version=" + version + "\n" in props and "artifactId=native-provider\n" in props,
            "Capsule publisher metadata missing",
        )
        # Compare original stock classes with actual resolved publisher JARs, not source mirrors.
        for component in components:
            if component["group"] != "org.apache.poi":
                continue
            raw = component["sha256"]
            require(
                isinstance(raw, str) and re.fullmatch(r"[0-9a-f]{64}", raw), "Runtime component requires raw64 SHA256"
            )
            path = Path(component["file"])
            require(sha_file(path) == "sha256:" + raw, "Resolved vendor artifact changed")
            with zipfile.ZipFile(path) as upstream:
                for name in upstream.namelist():
                    if name.startswith("org/apache/poi/") and name.endswith(".class"):
                        require(z.read(name) == upstream.read(name), "Parent stock provider class was modified")
                        stock_count += 1
        require(stock_count > 0, "No original stock provider class comparison executed")
        project = [n for n in names if n.startswith("dev/erst/") and n.endswith(".class")]
        require(project, "Missing project classes")
        for name in project:
            verify_class_header(z.read(name), name, expected_major)
        require(
            not any(n.startswith(("org/junit/", "org/pitest/", "com/tngtech/archunit/")) for n in names),
            "Test tools leaked into delivery JAR",
        )
    jar_sha = sha_file(jar)
    verify_launcher_archives(assets, version, jar_sha, legal)
    return {
        "stockProviderClassesCompared": stock_count,
        "repairClasses": len(classes),
        "sourceUnits": len(manifest["sources"]),
        "projectClasses": len(project),
        "classFileMajor": expected_major,
        "jarSha256": jar_sha,
    }


def build_parameters(value):
    return {
        "GRIDGRIND_VERSION": value["version"],
        "GRIDGRIND_REVISION": value["sourceCommit"],
        "SOURCE_DATE_EPOCH": str(value["epoch"]),
    }


def verify_runtime_provenance(runtime, parameters):
    expected = {"build-arg:" + name: contents for name, contents in parameters.items()}
    for platform, statements in runtime["statements"].items():
        provenance = statements["https://slsa.dev/provenance/v1"]["predicate"]
        external = provenance["buildDefinition"]["externalParameters"]
        request = external["request"]
        require(
            external["configSource"]["path"] == "Dockerfile"
            and all(request["args"].get(name) == value for name, value in expected.items()),
            "Provenance does not identify the staged runtime recipe and parameters: " + platform,
        )


def build_oci(value, source=False, jar_sha=None):
    role = "source" if source else "runtime"
    archive = DELIVERY / "oci" / (role + ".oci.tar")
    archive.parent.mkdir(parents=True, exist_ok=True)
    tag = "gridgrind-candidate:%s-%s-%s%s" % (
        value["version"],
        value["runId"],
        value["runAttempt"],
        "-sources" if source else "",
    )
    parameters = build_parameters(value)
    if not source:
        parameters["GRIDGRIND_JAR_SHA256"] = jar_sha[7:]
    args = [
        "docker",
        "buildx",
        "build",
        "--platform",
        "linux/amd64,linux/arm64",
        "--tag",
        tag,
        "--output",
        "type=oci,dest=" + str(archive),
    ]
    for name, contents in parameters.items():
        args.extend(("--build-arg", name + "=" + contents))
    if source:
        args += [
            "--file",
            "release/Dockerfile.sources",
            "--provenance=false",
            "--sbom=false",
            str(WORK / "source-image-payload"),
        ]
    else:
        context = WORK / "runtime-context"
        verify_context(context, input_hashes(Path.cwd(), value["sourceCommit"]), jar_sha, value["version"])
        args += [
            "--provenance=mode=max",
            "--attest",
            "type=sbom,generator=docker.io/docker/buildkit-syft-scanner@sha256:a190379321cf51fba8c284a1834555b55e7bf58d577d574db23370461defc430",
            str(context),
        ]
    run_logged(args, role + "-oci-build.log")
    layout = WORK / (role + "-layout")
    root = unpack(archive, layout)
    result = inspect(layout, root, role)
    if not source:
        verify_runtime_provenance(result, parameters)
    # Keep full statements for immediate scanner/content checks in memory. Their
    # immutable raw bytes already live in the OCI; do not duplicate multi-MiB
    # predicates into the small graph summary consumed by seal.
    write_json(WORK / (role + "-inspection.json"), {key: result[key] for key in ("graph", "platforms", "graphSha256")})
    return archive, layout, result, tag


def verify_runtime_images(value, runtime, jar_sha):
    version = value["version"]
    bindings = {}
    platform_receipts = {}
    retained_root = runtime["graph"]["root"]["digest"]
    for arch in ("amd64", "arm64"):
        platform = "linux/" + arch
        expected = runtime["platforms"][platform]["digest"]
        result = command(
            ["docker", "image", "inspect", "--platform", platform, retained_root], capture_output=True, text=True
        )
        selected = json.loads(result.stdout)[0]
        require(
            selected["Os"] + "/" + selected["Architecture"] == platform
            and selected.get("Descriptor", {}).get("digest") == expected,
            "Selected test platform/config does not bind reviewed manifest",
        )
        labels = selected.get("Config", {}).get("Labels", {})
        require(
            labels.get("dev.erst.gridgrind.jar.sha256") == jar_sha[7:]
            and labels.get("org.opencontainers.image.version") == version
            and labels.get("org.opencontainers.image.revision") == value["sourceCommit"],
            "Selected image labels differ from the staged artifact identity",
        )
        output = command(
            [
                "docker",
                "run",
                "--rm",
                "--platform",
                platform,
                "--entrypoint",
                "sha256sum",
                retained_root,
                "/app/gridgrind.jar",
            ],
            capture_output=True,
            text=True,
        ).stdout
        require(output.split()[0] == jar_sha[7:], "Image JAR differs from retained JAR")
        bindings[platform] = retained_root
        retained_results = WORK / ("container-results-" + arch)
        require(
            not os.path.lexists(RUNTIME_TEST_RESULTS) and not os.path.lexists(retained_results),
            "Runtime tests require a new report directory for " + platform,
        )
        run_logged(
            [
                "./gradlew",
                ":cli:containerTest",
                "--no-build-cache",
                "--no-configuration-cache",
                "-Pversion=" + version,
                "-PcontainerImage=" + retained_root,
                "-PcontainerPlatform=" + platform,
            ],
            "container-" + arch + ".log",
        )
        xml_counts(RUNTIME_TEST_RESULTS)
        RUNTIME_TEST_RESULTS.rename(retained_results)
        platform_receipts[platform] = {
            "containerPlatformProperty": platform,
            "retainedIndex": runtime["graph"]["root"]["digest"],
            "operationalImageRoot": retained_root,
            "selectedInspectionId": selected["Id"],
            "platformManifest": expected,
            "selectedConfigArchitecture": selected["Architecture"],
            "jarSha256": jar_sha,
        }
    return bindings, platform_receipts


def assemble(component_file, component_files):
    value = read_json(WORK / "identity.json")
    version = value["version"]
    require(not DELIVERY.exists(), "Delivery staging must be absent")
    # Refuse unusable portable evidence before building and testing OCI images.
    verify_deterministic_reports()
    assets = DELIVERY / "assets"
    assets.mkdir(parents=True)
    for source, name in [
        (Path("cli/build/jars/shadowJar/gridgrind.jar"), "gridgrind.jar"),
        (Path("cli/build/distributions") / ("gridgrind-" + version + ".zip"), "gridgrind-" + version + ".zip"),
        (Path("cli/build/distributions") / ("gridgrind-" + version + ".tar"), "gridgrind-" + version + ".tar"),
    ]:
        copy_file(source, assets / name)
    owned = assets / ("gridgrind-" + version + "-sources.tar.gz")
    owned_proof = create_archive(owned, value["sourceCommit"], version, value["epoch"])
    components = read_json(component_file)
    require(
        components.get("formatVersion") == 1 and components.get("components"), "Resolved runtime inventory is empty"
    )
    legal_files = legal_names(components.get("legalFiles"))
    local_files = read_json(component_files)
    require(
        local_files.get("formatVersion") == 1 and local_files.get("components"),
        "Resolved vendor file inventory is empty",
    )
    components = components["components"]
    files = local_files["components"]
    require(
        [{k: v for k, v in row.items() if k != "file"} for row in files] == components,
        "Runtime file map differs from public component facts",
    )
    content = inspect_content(assets / "gridgrind.jar", files, version, assets, legal_files)
    jar_sha = content["jarSha256"]
    stage_context(
        Path.cwd(), assets / "gridgrind.jar", WORK / "runtime-context", jar_sha, version, value["sourceCommit"]
    )
    write_json(
        WORK / "delivery-content.json",
        {
            "status": "PASS",
            **content,
            "ownedSource": owned_proof,
            "runtimeRecipeInputs": input_hashes(Path.cwd(), value["sourceCommit"]),
        },
    )
    runtime_archive, runtime_layout, runtime, tag = build_oci(value, jar_sha=jar_sha)
    check_sbom(runtime, components)
    store_version = properties("release/transfer-tools.properties")["DOCKER_SERVER_VERSION"]
    load_for_testing(runtime_archive, runtime, tag, store_version)
    require(sha_file(assets / "gridgrind.jar") == jar_sha, "Retained delivery JAR changed after OCI assembly")
    bindings, platform_receipts = verify_runtime_images(value, runtime, jar_sha)
    require(not os.path.lexists(DEVCONTAINER_TEST_RESULTS), "Devcontainer tests require a new report directory")
    run_logged(
        ["./gradlew", ":cli:devcontainerTest", "--no-build-cache", "--no-configuration-cache", "-Pversion=" + version],
        "devcontainer.log",
    )
    write_json(WORK / "runtime-test-bindings.json", platform_receipts)
    pins = properties("release/container-runtime.properties")
    vendor = WORK / "vendor"
    vendor.mkdir()
    import urllib.request

    vendor_inputs = []
    for role, url_key, hash_key in [
        ("source", "TEMURIN_SOURCE_URL", "TEMURIN_SOURCE_SHA256"),
        ("build", "TEMURIN_BUILD_URL", "TEMURIN_BUILD_SHA256"),
    ]:
        output = vendor / (role + ".tar.gz")
        with urllib.request.urlopen(pins[url_key], timeout=60) as source_stream, output.open("xb") as dest:
            size = 0
            for block in iter(lambda: source_stream.read(1024 * 1024), b""):
                size += len(block)
                require(size < 2 * 1024**3, "Vendor source exceeds acquisition bound")
                dest.write(block)
        require(sha_file(output) == "sha256:" + pins[hash_key], "Full vendor source checksum mismatch")
        vendor_inputs.append(output)
    source_dir = WORK / "container-sources"
    # Explicit platform selectors avoid Docker's host-architecture default for a shared retained index.
    run_logged(
        [
            "python3",
            "-m",
            "release_tooling.prepare_container_sources",
            "--image",
            "linux/amd64=" + bindings["linux/amd64"],
            "--image",
            "linux/arm64=" + bindings["linux/arm64"],
            "--version",
            version,
            "--output",
            str(source_dir),
            "--vendor-source",
            str(vendor_inputs[0]),
            "--vendor-build-source",
            str(vendor_inputs[1]),
        ],
        "source-collection.log",
    )
    for suffix in (".tar.gz", ".manifest.json", ".sha256"):
        name = "gridgrind-container-sources-" + version + suffix
        copy_file(source_dir / name, assets / name)
    correspondence = read_json(assets / ("gridgrind-container-sources-" + version + ".manifest.json"))
    require(
        {r["platform"]: r["manifestDigest"] for r in correspondence["images"]}
        == {p: d["digest"] for p, d in runtime["platforms"].items()},
        "Source correspondence binds another platform manifest",
    )
    source_content = inspect_container_sources(assets, version, correspondence)
    payload = WORK / "source-image-payload"
    payload.mkdir()
    source_files = [owned] + [
        assets / ("gridgrind-container-sources-" + version + s) for s in (".tar.gz", ".manifest.json", ".sha256")
    ]
    for path in source_files:
        copy_file(path, payload / path.name)
    source_archive, source_layout, source_image, _ = build_oci(value, True)
    source_payload(source_layout, source_image, source_files)
    write_json(
        WORK / "oci-source-sbom.json",
        {
            "status": "PASS",
            "runtimeGraphSha256": runtime["graphSha256"],
            "sourceGraphSha256": source_image["graphSha256"],
            "componentCount": len(components),
            "deliveredSourceContent": source_content,
            "sourceManifestSha256": sha_file(assets / ("gridgrind-container-sources-" + version + ".manifest.json")),
        },
    )
    # Discriminating controls consume copies, never corrupt retained producer bytes.
    victim = next(
        name
        for name, row in runtime["graph"]["nodes"].items()
        if row["mediaType"]
        not in {"application/vnd.oci.image.index.v1+json", "application/vnd.oci.image.manifest.v1+json"}
    )
    original = runtime_layout / "blobs/sha256" / victim[7:]
    backup = WORK / "negative-blob-backup"
    shutil.copyfile(original, backup)
    negatives = []
    try:
        original.unlink()
        try:
            inspect(runtime_layout, runtime["graph"]["root"], "runtime")
        except (CandidateError, OSError):
            negatives.append("missing-blob-rejected")
        original.write_bytes(b"changed")
        try:
            inspect(runtime_layout, runtime["graph"]["root"], "runtime")
        except (CandidateError, OSError):
            negatives.append("mutated-blob-rejected")
    finally:
        shutil.copyfile(backup, original)
        backup.unlink()
    require(len(negatives) == 2, "OCI validator negative control did not reject corruption")
    write_json(WORK / "oci-negative-controls.json", {"status": "PASS", "cases": negatives})
    inspect(runtime_layout, runtime["graph"]["root"], "runtime")
    sums = "".join(sha_file(p)[7:] + "  " + p.name + "\n" for p in sorted(assets.iterdir()))
    (assets / "SHA256SUMS").write_text(sums)
    copy_file("build/release-notes.md", DELIVERY / "release-notes.md")
    # Preserve actual resolver facts while portable consumers use GAVs, not cache filenames.
    copy_file(component_file, DELIVERY / "evidence/runtime-components.json")
    return value


def seal():
    value = read_json(WORK / "identity.json")
    evidence = DELIVERY / "evidence"
    evidence.mkdir(exist_ok=True)

    totals = {k: 0 for k in ("tests", "failures", "errors", "skipped")}
    with tarfile.open(evidence / "deterministic-results.tar.gz", "w:gz") as archive:
        for lane in DETERMINISTIC_LANES:
            counts = xml_counts(lane)
            for key in totals:
                totals[key] += counts[key]
            for file in sorted(Path(lane).glob("TEST-*.xml")):
                archive.add(file, arcname=file.as_posix())
    suites = [
        {
            "id": "deterministic",
            "status": "PASS",
            **totals,
            "evidence": ["evidence/deterministic-results.tar.gz", "evidence/check.log"],
        }
    ]
    fuzz_trials = verify_fuzz_log(WORK / "active-fuzz.log", fuzz_seed_count(), FUZZ_MAX_TRIALS)
    suites.append(
        {
            "id": "active-fuzz",
            "status": "PASS",
            "tests": fuzz_trials,
            "failures": 0,
            "errors": 0,
            "skipped": 0,
            "evidence": ["evidence/active-fuzz.log"],
        }
    )
    mutations = verify_mutations_xml(Path("core/build/reports/pitest/mutations.xml"))
    copy_file("core/build/reports/pitest/mutations.xml", evidence / "mutations.xml")
    suites.append(
        {
            "id": "bounded-pit",
            "status": "PASS",
            "tests": mutations,
            "failures": 0,
            "errors": 0,
            "skipped": 0,
            "evidence": ["evidence/mutations.xml", "evidence/bounded-pit.log"],
        }
    )
    for arch in ("amd64", "arm64"):
        folder = WORK / ("container-results-" + arch)
        counts = xml_counts(folder)
        with tarfile.open(evidence / ("runtime-" + arch + "-results.tar.gz"), "w:gz") as archive:
            for f in folder.glob("TEST-*.xml"):
                archive.add(f, arcname=f.name)
        suites.append(
            {
                "id": "runtime-" + arch,
                "status": "PASS",
                **counts,
                "evidence": [
                    "evidence/runtime-" + arch + "-results.tar.gz",
                    "evidence/container-" + arch + ".log",
                    "evidence/runtime-test-bindings.json",
                ],
            }
        )
    counts = xml_counts(DEVCONTAINER_TEST_RESULTS)
    with tarfile.open(evidence / "devcontainer-results.tar.gz", "w:gz") as archive:
        for f in DEVCONTAINER_TEST_RESULTS.glob("TEST-*.xml"):
            archive.add(f, arcname=f.name)
    suites.append(
        {
            "id": "devcontainer",
            "status": "PASS",
            **counts,
            "evidence": ["evidence/devcontainer-results.tar.gz", "evidence/devcontainer.log"],
        }
    )
    for name in ("delivery-content", "oci-source-sbom"):
        report = read_json(WORK / (name + ".json"))
        require(report["status"] == "PASS", "Missing completed artifact QA")
        suites.append(
            {
                "id": name,
                "status": "PASS",
                "tests": 1,
                "failures": 0,
                "errors": 0,
                "skipped": 0,
                "evidence": ["evidence/" + name + ".json"],
            }
        )
    for file in sorted(WORK.glob("*.log")):
        copy_file(file, evidence / file.name)
    for name in (
        "delivery-content.json",
        "oci-source-sbom.json",
        "oci-negative-controls.json",
        "runtime-inspection.json",
        "source-inspection.json",
        "runtime-test-bindings.json",
    ):
        copy_file(WORK / name, evidence / name)
    checks = validate_checks(
        {
            "formatVersion": 1,
            "status": "PASS",
            "suites": suites,
            "negativeControls": ["evidence/control-tests.log", "evidence/oci-negative-controls.json"],
        },
    )
    verify_retained_execution(DELIVERY, checks)
    require(
        not git("status", "--porcelain", "--untracked-files=all").strip(),
        "Release checks changed committed source inputs",
    )
    projection = source_projection(value["sourceCommit"])
    owned_projection = read_json(WORK / "delivery-content.json")["ownedSource"]["projection"]
    require(projection == owned_projection, "Source projection changed since owned archive creation")
    inputs = working_input_hashes(value["sourceCommit"], projection)
    rows = inventory(DELIVERY)
    oci = {}
    for role in ("runtime", "source"):
        result = read_json(WORK / (role + "-inspection.json"))
        oci[role] = {
            "path": "oci/" + role + ".oci.tar",
            "root": result["graph"]["root"]["digest"],
            "graphSha256": result["graphSha256"],
        }
    write_json(
        DELIVERY / (LINUX_STAGE + ".json"),
        {
            "formatVersion": 1,
            "role": LINUX_STAGE,
            "identity": value,
            "inventory": rows,
            "inventorySha256": sha_bytes(canonical(rows)),
            "inputHashes": inputs,
            "oci": oci,
            "checks": checks,
        },
    )
    load_delivery(DELIVERY)


ACTIVE_PHASE = None


def preparation_failure(error):
    """Keep known safe guards, never exception payloads/locals/credentials."""
    known = isinstance(error, CandidateError)
    reason = str(error) if known else "Unexpected failure; inspect retained stack locations"
    frames = [
        {"file": Path(frame.filename).name, "line": frame.lineno, "function": frame.name}
        for frame in traceback.extract_tb(error.__traceback__)[-16:]
    ]
    value = {
        "formatVersion": 1,
        "status": "STOPPED",
        "phase": ACTIVE_PHASE,
        "failureType": type(error).__name__,
        "reason": reason,
        "frames": frames,
    }
    retained = True
    try:
        if WORK.is_symlink() or WORK.parent.is_symlink():
            raise OSError("Indirect diagnostics directory")
        WORK.mkdir(parents=True, exist_ok=True)
        with (WORK / "preparation-error.json").open("xb") as diagnostic:
            diagnostic.write(canonical(value) + b"\n")
    except OSError:
        retained = False
    suffix = "" if retained else " Diagnostic file could not be retained."
    return (
        "Release preparation stopped: "
        + value["failureType"]
        + ": "
        + reason
        + ". No candidate/publication is permitted."
        + suffix
    )


def main():
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest="command", required=True)
    b = sub.add_parser("begin")
    b.add_argument("--version", required=True)
    b.add_argument("--source", required=True)
    a = sub.add_parser("assemble")
    a.add_argument("--components", type=Path, required=True)
    a.add_argument("--component-files", type=Path, required=True)
    controls = sub.add_parser("control-tests")
    controls.add_argument("--report", type=Path)
    sub.add_parser("verify-deterministic-reports")
    for phase in ("fuzz", "mutate"):
        sub.add_parser(phase).add_argument("--version", required=True)
    sub.add_parser("seal")
    args = p.parse_args()
    global ACTIVE_PHASE
    ACTIVE_PHASE = args.command
    if args.command == "begin":
        begin(args.version, args.source)
    elif args.command == "assemble":
        assemble(args.components, args.component_files)
    elif args.command == "control-tests":
        if args.report is None:
            successful = release_control_tests()
        else:
            # Keep test diagnostics on their real process streams and retain only
            # unittest result lines in the report used to seal the delivery.
            with args.report.open("x", encoding="utf-8") as report:
                successful = release_control_tests(report)
            print(evidence_bytes(args.report).decode("utf-8"), end="")
            if successful:
                verify_control_log(args.report)
        if not successful:
            p.exit(1, "Required release-control tests failed or skipped.\n")
    elif args.command == "verify-deterministic-reports":
        verify_deterministic_reports()
    elif args.command in ("fuzz", "mutate"):
        exercise(args.command, args.version)
    else:
        seal()


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        raise SystemExit(preparation_failure(error)) from None
