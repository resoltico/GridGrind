"""Simulate the artifact service while verifying its actual ZIP payload bytes."""

import copy
import gzip
import hashlib
import io
import json
import shutil
import subprocess
import sys
import tarfile
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from test_release_evidence import PASSING_MUTATIONS, PASSING_SUITE

from release_tooling import portable_linux_lifecycle_evidence as linux_lifecycle
from release_tooling import portable_windows
from release_tooling import release_oci as oci
from release_tooling import release_targets as join
from release_tooling.portable_archive import make_archive
from release_tooling.portable_pair import verify_pair
from release_tooling.portable_targets import TARGETS, asset_names, target_job, target_role, targets_for
from release_tooling.prepare_linux_target import release_input
from release_tooling.release_artifacts import download_prepared
from release_tooling.release_candidate import (
    CandidateError,
    Github,
    canonical,
    inventory,
    platform_neutral_asset_names,
    role_name,
    sha_bytes,
    sha_file,
    source_asset_names,
)
from release_tooling.release_delivery import DETERMINISTIC_LANES, FUZZ_HARNESS, fuzz_seed_count

IDENTITY = {
    "repository": "resoltico/GridGrind",
    "version": "0.80.0",
    "sourceCommit": "1" * 40,
    "epoch": 1,
    "workflowId": 2,
    "workflowPath": ".github/workflows/release.yml",
    "workflowCommit": "1" * 40,
    "runId": 3,
    "runAttempt": 4,
}
JAR = b"independently retained JAR bytes\n"
JAR_SHA = "sha256:" + hashlib.sha256(JAR).hexdigest()
require_complete_target = join.target_receipt


class ArtifactService:
    require_jobs = Github.require_jobs
    validate_run = Github.validate_run

    def __init__(self):
        self.payload = {}
        self.names = {}
        self.downloaded = []
        self.branch = {"protected": True, "commit": {"sha": "1" * 40}}
        self.workflow = {"id": 2, "path": ".github/workflows/release.yml"}
        self.run = {
            "workflow_id": 2,
            "event": "workflow_dispatch",
            "head_branch": "main",
            "head_sha": "1" * 40,
            "run_attempt": 4,
            "status": "in_progress",
        }
        self.jobs = [
            {
                "name": name,
                "run_id": 3,
                "run_attempt": 4,
                "head_sha": "1" * 40,
                "status": "completed",
                "conclusion": "success",
                "created_at": "2026-12-17T03:00:00Z",
                "started_at": "2026-12-17T03:00:01Z",
                "completed_at": "2026-12-17T03:01:00Z",
            }
            for name in ["Prepare Linux delivery", *(target_job(t) for t in TARGETS)]
        ]

    def get(self, endpoint):
        if endpoint == "/branches/main":
            return self.branch
        if endpoint == "/actions/workflows/release.yml":
            return self.workflow
        if endpoint == "/git/commits/" + "1" * 40:
            return {"sha": "1" * 40, "committer": {"date": "1970-01-01T00:00:01Z"}}
        if endpoint == "/actions/runs/3":
            return self.run
        if endpoint == "/actions/runs/3/jobs?filter=all&per_page=100&page=1":
            return {"jobs": self.jobs}
        if endpoint == "/actions/runs/3/artifacts?per_page=100&page=1":
            return {"artifacts": [{"id": identifier, "name": name} for identifier, name in self.names.items()]}
        raise AssertionError(f"Unexpected service request: {endpoint}")

    def artifact(self, ident):
        path = self.payload[ident]
        return {
            "id": ident,
            "name": self.names[ident],
            "size_in_bytes": path.stat().st_size,
            "expired": False,
            "digest": sha_file(path),
            "workflow_run": {"id": 3, "head_branch": "main", "head_sha": "1" * 40},
        }

    def download(self, ident, dest, expected):
        self.downloaded.append(ident)
        shutil.copyfile(self.payload[ident], dest)


@unittest.skipIf(sys.platform == "win32", "release join fixtures stage portable archives with POSIX file modes")
class JoinTest(unittest.TestCase):
    def setUp(self):
        self.work = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.vendor_dir = self.work
        self.api = ArtifactService()
        self.references = {}
        self.folders = {}
        self.expected_pairs = {}
        self.pair_calls = []
        linux = self.work / "linux"
        linux.mkdir()
        self.neutral_fixture(linux)
        self.add_role(join.LINUX_STAGE, linux, 7)
        stage = self.work / "stage"
        join.stage_jar(linux, stage, self.references[join.LINUX_STAGE])
        self.add_role(join.JAR_ROLE, stage, 8)
        for i, target in enumerate(TARGETS, 9):
            directory = self.work / target
            directory.mkdir()
            (directory / "evidence").mkdir()
            (directory / "evidence/fixture.log").write_text("Synthetic service response used for negative controls.")
            archive, installer = asset_names(IDENTITY["version"], target)
            self.image(target, directory / archive)
            self.helper(target, directory / installer)
            self.expected_pairs[target] = (sha_file(directory / archive), sha_file(directory / installer))
            cell = TARGETS[target]
            releases = {"Ubuntu": "26.04.1", "macOS": "15.8.2", "Windows 11": "25H2"}
            self.write(
                directory / join.RECEIPT,
                {
                    "formatVersion": 2,
                    "identity": IDENTITY,
                    "target": target,
                    "stage": self.references[join.JAR_ROLE],
                    "jarSha256": JAR_SHA,
                    "archive": self.record(directory / archive),
                    "installer": self.record(directory / installer),
                    "host": {
                        "system": cell.system,
                        "release": releases[cell.system],
                        "build": "fixture",
                        "machine": cell.machine,
                        "process": cell.machine,
                        "filesystem": cell.filesystem,
                        "native": True,
                    },
                },
            )
            self.add_role(target_role(target), directory, i)
        self.verifier = self.enterContext(patch.object(join, "verify_pair", side_effect=self.verify_fixture_pair))
        self.enterContext(patch.object(join, "verify_workbooks", return_value=({"evidence/fixture.log"}, ["fixture"])))
        self.enterContext(patch.object(join, "verify_linux_lifecycle", return_value=(set(), ["lifecycle-fixture"])))
        self.enterContext(patch.object(join, "verify_linux_jvm_denials", return_value=(set(), ["denial-fixture"])))
        self.enterContext(
            patch.object(join.macos_evidence, "verify_role", return_value=({"evidence/fixture.log"}, ["fixture"]))
        )
        # The transport fixture substitutes the currently gated acceptance step.
        self.enterContext(patch.object(join, "target_receipt", side_effect=join.inspect_target))

    def neutral_fixture(self, linux):
        version = IDENTITY["version"]
        assets = linux / "assets"
        assets.mkdir()
        (linux / "evidence").mkdir()
        (linux / "oci").mkdir()
        for name in platform_neutral_asset_names(version) - {"SHA256SUMS"}:
            (assets / name).write_bytes(JAR if name == "gridgrind.jar" else name.encode())
        entry = f"gridgrind-{version}/lib/gridgrind.jar"
        with zipfile.ZipFile(assets / f"gridgrind-{version}.zip", "w") as archive:
            archive.writestr(entry, JAR)
        with tarfile.open(assets / f"gridgrind-{version}.tar", "w") as archive:
            info = tarfile.TarInfo(entry)
            info.size = len(JAR)
            archive.addfile(info, io.BytesIO(JAR))
        (assets / "SHA256SUMS").write_bytes(join.asset_checksums({row["path"]: row for row in inventory(linux)}))
        source_name = f"gridgrind-{version}-sources.tar.gz"
        producer = linux / "evidence"
        self.write(
            producer / "delivery-content.json",
            {
                "status": "PASS",
                "jarSha256": JAR_SHA,
                "ownedSource": {
                    "commit": IDENTITY["sourceCommit"],
                    "name": source_name,
                    "sha256": sha_file(assets / source_name),
                },
            },
        )
        records = {role: self.oci_fixture(linux, role) for role in ("runtime", "source")}
        self.write(
            producer / "oci-source-sbom.json",
            {
                "status": "PASS",
                "sourceManifestSha256": sha_file(assets / f"gridgrind-container-sources-{version}.manifest.json"),
                **{role + "GraphSha256": row["graphSha256"] for role, row in records.items()},
            },
        )
        suites = (
            "deterministic",
            "active-fuzz",
            "bounded-pit",
            "runtime-amd64",
            "runtime-arm64",
            "devcontainer",
            "delivery-content",
            "oci-source-sbom",
        )
        counts = self.execution_fixture(producer)
        checks = {
            "formatVersion": 1,
            "status": "PASS",
            "negativeControls": ["evidence/delivery-content.json"],
            "suites": [
                {
                    "id": name,
                    "status": "PASS",
                    "tests": counts.get(name, 1),
                    "failures": 0,
                    "errors": 0,
                    "skipped": 0,
                    "evidence": ["evidence/delivery-content.json"],
                }
                for name in suites
            ],
        }
        rows = inventory(linux)
        self.write(
            linux / "linux-stage.json",
            {
                "formatVersion": 1,
                "role": join.LINUX_STAGE,
                "identity": IDENTITY,
                "inventory": rows,
                "inventorySha256": sha_bytes(canonical(rows)),
                "inputHashes": [{"path": "source.txt", "size": 1, "sha256": JAR_SHA}],
                "oci": records,
                "checks": checks,
            },
        )

    def execution_fixture(self, evidence):
        raw = PASSING_SUITE.encode()
        for lane, directories in [
            ("deterministic", DETERMINISTIC_LANES),
            ("runtime-amd64", ("",)),
            ("runtime-arm64", ("",)),
            ("devcontainer", ("",)),
        ]:
            with tarfile.open(evidence / f"{lane}-results.tar.gz", "w:gz") as archive:
                for directory in directories:
                    name = f"{directory}/TEST-fixture.xml" if directory else "TEST-fixture.xml"
                    entry = tarfile.TarInfo(name)
                    entry.size = len(raw)
                    archive.addfile(entry, io.BytesIO(raw))
        seeds = fuzz_seed_count()
        (evidence / "active-fuzz.log").write_text(
            f"> Task :fuzz\nActive JQF harness: {FUZZ_HARNESS}\n"
            "Active JQF JVM: 27.0.1.1+4 (Eclipse Temurin)\n"
            "Verified JQF instrumentation: /work/jqf-instrument.jar\n"
            "[INFO] Instrumenting: dev/erst/gridgrind/json/intake/Request... Done!\n"
            f"JQF completed {seeds + 1} trials; seeds executed={seeds}/{seeds}; product coverage probes=13\n"
            "BUILD SUCCESSFUL in 1s\n"
        )
        (evidence / "mutations.xml").write_text(PASSING_MUTATIONS)
        (evidence / "control-tests.log").write_text(
            "test_one (test_control.ControlTest.test_one) ... ok\n\nRan 1 test in 0.125s\n\nOK\n"
        )
        return {"deterministic": len(DETERMINISTIC_LANES), "active-fuzz": seeds + 1}

    def oci_fixture(self, linux, role, changes=None):
        with tempfile.TemporaryDirectory(dir=self.work) as scratch:
            layout = Path(scratch)
            blobs = layout / "blobs/sha256"
            blobs.mkdir(parents=True)

            def put(value, media):
                raw = value if isinstance(value, bytes) else canonical(value)
                digest = sha_bytes(raw)
                (blobs / digest[7:]).write_bytes(raw)
                return {"digest": digest, "mediaType": media, "size": len(raw)}

            if role == "runtime":
                files = {"app/gridgrind.jar": JAR}
            else:
                files = {
                    f"sources/{name}": (linux / "assets" / name).read_bytes()
                    for name in source_asset_names(IDENTITY["version"])
                }
            entries = []
            for arch in ("amd64", "arm64"):
                layer = io.BytesIO()
                with tarfile.open(fileobj=layer, mode="w") as archive:
                    for name, payload in {**files, **(changes or {}).get(arch, {})}.items():
                        member = tarfile.TarInfo(name)
                        member.size = len(payload)
                        archive.addfile(member, io.BytesIO(payload))
                layer = put(gzip.compress(layer.getvalue(), mtime=0), "application/vnd.oci.image.layer.v1.tar+gzip")
                config = put({"os": "linux", "architecture": arch, "config": {}}, oci.CONFIG)
                manifest = put(
                    {"schemaVersion": 2, "mediaType": oci.MANIFEST, "config": config, "layers": [layer]}, oci.MANIFEST
                )
                entries.append({**manifest, "platform": {"os": "linux", "architecture": arch}})
                if role == "runtime":
                    predicates = {
                        "https://spdx.dev/Document": {"packages": [{"name": "fixture"}]},
                        "https://slsa.dev/provenance/v1": {"buildDefinition": {"buildType": "fixture"}},
                    }
                    attestations = [
                        put(
                            {
                                "_type": "https://in-toto.io/Statement/v1",
                                "subject": [{"digest": {"sha256": manifest["digest"][7:]}}],
                                "predicateType": kind,
                                "predicate": payload,
                            },
                            oci.ATTESTATION,
                        )
                        for kind, payload in predicates.items()
                    ]
                    attestation = put(
                        {
                            "schemaVersion": 2,
                            "mediaType": oci.MANIFEST,
                            "config": config,
                            "layers": attestations,
                            "subject": manifest,
                        },
                        oci.MANIFEST,
                    )
                    entries.append(
                        {
                            **attestation,
                            "platform": {"os": "unknown", "architecture": "unknown"},
                            "annotations": {
                                "vnd.docker.reference.type": "attestation-manifest",
                                "vnd.docker.reference.digest": manifest["digest"],
                            },
                        }
                    )
            root = put({"schemaVersion": 2, "mediaType": oci.INDEX, "manifests": entries}, oci.INDEX)
            self.write(layout / "oci-layout", {"imageLayoutVersion": "1.0.0"})
            self.write(layout / "index.json", {"manifests": [root]})
            relative = f"oci/{role}.oci.tar"
            with tarfile.open(linux / relative, "w") as archive:
                for path in sorted(layout.rglob("*")):
                    if path.is_file():
                        archive.add(path, arcname=path.relative_to(layout).as_posix())
            summary = oci.inspect(layout, root, role)
        self.write(
            linux / f"evidence/{role}-inspection.json",
            {key: summary[key] for key in ("graph", "graphSha256", "platforms")},
        )
        if role == "runtime":
            tested = {
                platform: {
                    "operationalImageRoot": root["digest"],
                    "retainedIndex": root["digest"],
                    "platformManifest": member["digest"],
                    "containerPlatformProperty": platform,
                    "selectedConfigArchitecture": platform.removeprefix("linux/"),
                    "jarSha256": JAR_SHA,
                }
                for platform, member in summary["platforms"].items()
            }
            self.write(linux / "evidence/runtime-test-bindings.json", tested)
        return {"path": relative, "root": root["digest"], "graphSha256": summary["graphSha256"]}

    def verify_fixture_pair(self, target, version, archive, archive_sha, installer, jar, jar_sha, vendor, work):
        self.assertEqual(version, IDENTITY["version"])
        self.assertEqual(jar.read_bytes(), JAR)
        self.assertEqual(jar_sha, JAR_SHA[7:])
        self.assertEqual(archive_sha, sha_file(archive)[7:])
        self.assertEqual(vendor, self.vendor_dir)
        self.pair_calls.append(target)
        if (sha_file(archive), sha_file(installer)) != self.expected_pairs[target]:
            raise CandidateError("Fixture package verifier refused the pair")

    def write(self, path, value):
        path.write_text(json.dumps(value))

    def record(self, path):
        return {"path": path.name, "size": path.stat().st_size, "sha256": sha_file(path)}

    def helper(self, target, out):
        x64 = TARGETS[target].machine == "x64"
        if target.startswith("windows"):
            out.write_bytes(
                b"MZ"
                + bytes(58)
                + (64).to_bytes(4, "little")
                + b"PE\x00\x00"
                + (0x8664 if x64 else 0xAA64).to_bytes(2, "little")
            )
        elif target.startswith("linux"):
            out.write_bytes(b"\x7fELF\x02\x01\x01" + bytes(11) + (62 if x64 else 183).to_bytes(2, "little"))
        else:
            out.write_text("#!/bin/sh\n")

    def image(self, target, out, jar=JAR):
        root_name = "gridgrind-" + IDENTITY["version"]
        if target.startswith("windows"):
            with zipfile.ZipFile(out, "w") as archive:
                archive.writestr(root_name + "/lib/gridgrind.jar", jar)
        else:
            with tempfile.TemporaryDirectory(dir=self.work) as scratch:
                root = Path(scratch) / root_name
                (root / "lib").mkdir(parents=True)
                root.chmod(0o755)
                (root / "lib").chmod(0o755)
                (root / "lib/gridgrind.jar").write_bytes(jar)
                make_archive(root, out)

    def add_role(self, role, folder, ident, *, attempt=IDENTITY["runAttempt"]):
        blob = self.work / f"artifact-{ident}.zip"
        with zipfile.ZipFile(blob, "w") as archive:
            for path in sorted(folder.rglob("*")):
                if path.is_file():
                    archive.write(path, path.relative_to(folder).as_posix())
        self.folders[role] = folder
        self.api.payload[ident] = blob
        self.api.names[ident] = role_name(role, {**IDENTITY, "runAttempt": attempt})
        self.references[role] = {"id": ident, "digest": sha_file(blob)}

    def change_target(self, target, change):
        role = target_role(target)
        directory = self.folders[role]
        receipt = directory / join.RECEIPT
        value = json.loads(receipt.read_text())
        change(value, directory)
        self.write(receipt, value)
        self.add_role(role, directory, self.references[role]["id"])

    def verify(self, references=None):
        with tempfile.TemporaryDirectory(dir=self.work) as scratch:
            return join.verify_roles(self.api, IDENTITY, references or self.references, Path(scratch), self.work)

    def fetch_jar(self, jar_ref=None, linux_ref=None):
        return join.fetch_retained_jar(
            self.api,
            IDENTITY,
            jar_ref or self.references[join.JAR_ROLE],
            linux_ref or self.references[join.LINUX_STAGE],
            self.work / "native-jar",
        )

    def test_native_job_fetches_only_the_measured_small_role_while_run_is_in_progress(self):
        self.api.jobs = self.api.jobs[:1]
        jar_ref = self.references[join.JAR_ROLE]
        linux_ref = self.references[join.LINUX_STAGE]
        output = self.work / "native-jar"
        arguments = [
            "release_targets.py",
            "fetch-jar",
            "--repo",
            IDENTITY["repository"],
            "--version",
            "0.80.0",
            "--source",
            IDENTITY["sourceCommit"],
            "--run-id",
            "3",
            "--attempt",
            "4",
            "--retained-id",
            str(jar_ref["id"]),
            "--retained-digest",
            jar_ref["digest"][7:],
            "--linux-id",
            str(linux_ref["id"]),
            "--linux-digest",
            linux_ref["digest"],
            "--output",
            str(output),
        ]
        stdout = io.StringIO()
        with (
            patch.object(join, "Github", return_value=self.api),
            patch.object(sys, "argv", arguments),
            patch.dict("os.environ", {"GH_TOKEN": "fixture"}),
            redirect_stdout(stdout),
        ):
            join.main()
        self.assertEqual(self.api.downloaded, [jar_ref["id"]])
        self.assertEqual({path.name for path in output.iterdir()}, {"gridgrind.jar", "retained-jar.json"})
        self.assertEqual((output / "gridgrind.jar").read_bytes(), JAR)
        result = json.loads(stdout.getvalue())
        self.assertEqual(result["stage"], jar_ref)
        self.assertEqual(result["linuxStage"], linux_ref)
        self.assertEqual(result["identity"], IDENTITY)
        self.assertEqual(result["jar"], {"path": "gridgrind.jar", "size": len(JAR), "sha256": JAR_SHA})

    def test_native_fetch_rejects_wrong_authority_or_unsuccessful_current_producer(self):
        for record, change in [
            (self.api.workflow, {"path": ".github/workflows/other.yml"}),
            (self.api.run, {"workflow_id": 17}),
            (self.api.run, {"run_attempt": 3}),
            (self.api.run, {"head_sha": "9" * 40}),
            (self.api.run, {"event": "push"}),
            (self.api.branch, {"protected": False}),
            (self.api.branch, {"commit": {"sha": "8" * 40}}),
            (self.api.jobs[0], {"run_attempt": 3}),
            (self.api.jobs[0], {"conclusion": "skipped"}),
        ]:
            with self.subTest(change=change), patch.dict(record, change):
                with self.assertRaises(CandidateError):
                    self.fetch_jar()
                self.assertEqual(self.api.downloaded, [])
                self.assertFalse((self.work / "native-jar").exists())

    def test_linux_producer_binds_the_fetched_stage_and_jar_version(self):
        stage = self.work / "fetched"
        stage.mkdir()
        jar = stage / "gridgrind.jar"
        with zipfile.ZipFile(jar, "w") as package:
            package.writestr("META-INF/MANIFEST.MF", "Implementation-Version: 0.80.0\n")
        reference = self.references[join.JAR_ROLE]
        retained = {
            "identity": IDENTITY,
            "linuxStage": self.references[join.LINUX_STAGE],
            "linuxManifestSha256": "sha256:" + "d" * 64,
            "jar": self.record(jar),
        }
        self.write(stage / "retained-jar.json", {"formatVersion": 2, **retained})
        fetch_record = self.work / "fetch.json"
        self.write(fetch_record, {**retained, "stage": reference})
        args = SimpleNamespace(jar_stage=stage, release_input=fetch_record)
        self.assertEqual((jar, sha_file(jar), IDENTITY, reference), release_input(args))
        self.write(fetch_record, {**retained, "stage": reference, "linuxManifestSha256": "sha256:" + "e" * 64})
        with self.assertRaisesRegex(CandidateError, "differs from the downloaded retained JAR stage"):
            release_input(args)
        wrong_release = {**retained, "identity": {**IDENTITY, "version": "0.81.0"}}
        self.write(stage / "retained-jar.json", {"formatVersion": 2, **wrong_release})
        self.write(fetch_record, {**wrong_release, "stage": reference})
        with self.assertRaisesRegex(CandidateError, "retained JAR has another release version"):
            release_input(args)

    def test_native_fetch_refuses_other_service_roles_or_digests_before_download(self):
        jar_ref = self.references[join.JAR_ROLE]
        linux_ref = self.references[join.LINUX_STAGE]
        wrong_digest = "sha256:" + "f" * 64
        for jar, linux in [
            (jar_ref, jar_ref),
            (jar_ref, {**linux_ref, "digest": wrong_digest}),
            ({**jar_ref, "digest": wrong_digest}, linux_ref),
            (jar_ref, self.references[target_role("linux-arm64")]),
        ]:
            with self.subTest(jar=jar, linux=linux), self.assertRaises(CandidateError):
                self.fetch_jar(jar, linux)
        self.assertEqual(self.api.downloaded, [])
        self.assertFalse((self.work / "native-jar").exists())

    def test_native_fetch_requires_the_actual_transport_and_preserves_a_used_destination(self):
        output = self.work / "native-jar"
        output.mkdir()
        marker = output / "caller.txt"
        marker.write_text("keep")
        with self.assertRaisesRegex(CandidateError, "Choose a new retained JAR directory"):
            self.fetch_jar()
        self.assertEqual(marker.read_text(), "keep")
        self.assertEqual(self.api.downloaded, [])
        marker.unlink()
        output.rmdir()

        def malformed_transport(_identifier, destination, _expected):
            destination.write_bytes(b"wrong transport response")

        with (
            patch.object(self.api, "download", malformed_transport),
            self.assertRaisesRegex(CandidateError, "Service artifact transport digest mismatch"),
        ):
            self.fetch_jar()
        self.assertFalse(output.exists())

    def test_native_fetch_refuses_resealed_wrong_payload_and_leaves_no_stage(self):
        stage = self.folders[join.JAR_ROLE]
        receipt = stage / "retained-jar.json"
        good = json.loads(receipt.read_text())
        for changes, error in [
            ({"identity": {**IDENTITY, "runAttempt": 3}}, "another source or attempt"),
            ({"linuxStage": {"id": 42, "digest": "sha256:" + "d" * 64}}, "different Linux delivery"),
            ({"linuxManifestSha256": "unknown"}, "Expected a typed sha256 digest"),
            ({"jar": {**good["jar"], "sha256": "sha256:" + "e" * 64}}, "Asset bytes differ"),
        ]:
            with self.subTest(changes=changes):
                self.write(receipt, {**good, **changes})
                self.add_role(join.JAR_ROLE, stage, 8)
                with self.assertRaisesRegex(CandidateError, error):
                    self.fetch_jar()
                self.assertFalse((self.work / "native-jar").exists())
        self.write(receipt, good)
        (stage / "extra").write_text("unexpected")
        self.add_role(join.JAR_ROLE, stage, 8)
        with self.assertRaisesRegex(CandidateError, "ZIP members differ from declared role files"):
            self.fetch_jar()
        self.assertFalse((self.work / "native-jar").exists())

    def test_exact_five_roles_require_downloaded_payloads_and_trusted_jobs(self):
        result = self.verify()
        self.assertEqual(set(result["targets"]), set(TARGETS))
        self.assertEqual(result["jarSha256"], JAR_SHA)
        self.assertEqual(len(self.api.downloaded), 7)
        self.assertEqual(self.pair_calls, list(TARGETS))
        for replacement in [
            {**self.api.jobs[-1], "run_attempt": 5},
            {**self.api.jobs[-1], "run_attempt": 4.0},
            {**self.api.jobs[-1], "conclusion": "skipped"},
        ]:
            with self.subTest(replacement=replacement):
                self.api.jobs[-1] = replacement
                with self.assertRaises(CandidateError):
                    self.verify()
                self.assertEqual(len(self.api.downloaded), 7)

    def test_posix_preflight_downloads_only_the_measured_small_jar_and_native_roles(self):
        output = self.work / "independent"
        output.mkdir()
        report = join.inspect_posix_roles(self.api, IDENTITY, output, self.work)
        self.assertEqual(report["role"], "native-posix-preflight")
        self.assertEqual(set(report["targets"]), set(targets_for("darwin", "linux")))
        self.assertEqual(report["jarSha256"], JAR_SHA)
        self.assertEqual(self.pair_calls, list(targets_for("darwin", "linux")))
        self.assertEqual(
            self.api.downloaded,
            [8, *(self.references[target_role(target)]["id"] for target in targets_for("darwin", "linux"))],
        )
        self.assertNotIn(self.references[join.LINUX_STAGE]["id"], self.api.downloaded)

    def test_posix_preflight_refuses_duplicate_roles_and_unsuccessful_attempts_before_download(self):
        output = self.work / "independent"
        output.mkdir()
        self.api.names[45] = self.api.names[self.references[target_role("linux-arm64")]["id"]]
        with self.assertRaisesRegex(CandidateError, "Ambiguous artifact service role"):
            join.inspect_posix_roles(self.api, IDENTITY, output, self.work)
        del self.api.names[45]
        producer = next(job for job in self.api.jobs if job["name"] == target_job("linux-arm64"))
        producer["run_attempt"] -= 1
        with self.assertRaisesRegex(CandidateError, "Unexpected or missing contract fields"):
            join.inspect_posix_roles(self.api, IDENTITY, output, self.work)
        self.assertEqual(self.api.downloaded, [])

    def test_absence_wrong_service_digest_and_metadata_without_download(self):
        altered = copy.deepcopy(self.references)
        del altered[target_role("linux-x64")]
        with self.assertRaises(CandidateError):
            self.verify(altered)
        self.assertEqual(self.api.downloaded, [])
        altered = copy.deepcopy(self.references)
        altered[join.JAR_ROLE]["digest"] = "sha256:" + "f" * 64
        with self.assertRaisesRegex(CandidateError, "service digest changed"):
            self.verify(altered)
        self.api.download = lambda *args: None
        with self.assertRaises(FileNotFoundError):
            self.verify()

    def test_foreign_payload_resealed_with_wrong_inner_jar_refuses(self):
        def alter(proof, directory):
            f = directory / proof["archive"]["path"]
            f.unlink()
            self.image("linux-arm64", f, b"other JAR")
            proof["archive"] = self.record(f)

        self.change_target("linux-arm64", alter)
        with self.assertRaisesRegex(CandidateError, "Fixture package verifier refused"):
            self.verify()

    def test_native_host_stage_and_suite_cannot_be_substituted(self):
        target = "windows-arm64"
        self.change_target(target, lambda proof, _: proof["host"].update(native=False))
        with self.assertRaisesRegex(CandidateError, "Unqualified native host"):
            self.verify()

        def another_stage(proof, _):
            proof["host"]["native"] = True
            proof["stage"] = {"id": 42, "digest": self.references[join.JAR_ROLE]["digest"]}

        self.change_target(target, another_stage)
        with self.assertRaisesRegex(CandidateError, "another target, source, attempt, stage or JAR"):
            self.verify()

    def test_resealed_wrong_helper_machine_and_extra_bytes_refuse(self):
        def wrong_helper(proof, directory):
            f = directory / proof["installer"]["path"]
            self.helper("windows-x64", f)
            proof["installer"] = self.record(f)

        self.change_target("windows-arm64", wrong_helper)
        with self.assertRaisesRegex(CandidateError, "Fixture package verifier refused"):
            self.verify()

        def extra(proof, directory):
            f = directory / proof["installer"]["path"]
            self.helper("windows-arm64", f)
            proof["installer"] = self.record(f)
            (directory / "extra.txt").write_text("unexpected")

        self.change_target("windows-arm64", extra)
        with self.assertRaisesRegex(CandidateError, "Unexpected or missing target payload"):
            self.verify()

    def test_passing_windows_receipt_cannot_bypass_package_verifier(self):
        def verify_until_windows(*args):
            if args[0].startswith("windows-"):
                return verify_pair(*args)
            return self.verify_fixture_pair(*args)

        self.verifier.side_effect = verify_until_windows
        verify_transport = portable_windows.verify_transport
        run = subprocess.run

        def captured_transport(*args):
            def capture(*command, **kwargs):
                return run(*command, stderr=subprocess.PIPE, **kwargs)

            with patch.object(subprocess, "run", capture):
                return verify_transport(*args)

        with patch.object(portable_windows, "verify_transport", captured_transport):
            with self.assertRaises(subprocess.CalledProcessError) as refused:
                self.verify()
        self.assertIn("verify", refused.exception.cmd)
        self.assertIn(b"unsupported ZIP central directory envelope", refused.exception.stderr)

    def candidate_fixture(self):
        folder = self.work / "release"
        with tempfile.TemporaryDirectory(dir=self.work) as scratch:
            join.assemble_candidate(self.api, IDENTITY, self.references, Path(scratch), self.work, folder)
        self.add_role(join.PREPARED_ROLE, folder, 81)
        return folder

    def rebind_candidate_inventory(self, folder):
        candidate = folder / "candidate.json"
        record = json.loads(candidate.read_bytes())
        payload = inventory(folder, ("candidate.json",))
        self.write(candidate, {**record, "inventory": payload, "inventorySha256": sha_bytes(canonical(payload))})
        self.add_role(join.PREPARED_ROLE, folder, 81)

    def verify_candidate(self):
        refs = {role: row for role, row in self.references.items() if role != join.PREPARED_ROLE}
        with tempfile.TemporaryDirectory(dir=self.work) as scratch:
            return join.verify_candidate(
                self.api, IDENTITY, refs, self.references[join.PREPARED_ROLE], Path(scratch), self.work
            )

    def test_prepare_seals_only_the_currently_ungated_roles_and_rechecks_the_exact_artifact(self):
        def fetch_fixtures(destination, targets):
            self.assertEqual(list(targets), ["macos-arm64", "linux-x64", "linux-arm64"])
            self.vendor_dir = destination

        output = self.work / "prepared"
        with (
            tempfile.TemporaryDirectory(dir=self.work) as assembly,
            tempfile.TemporaryDirectory(dir=self.work) as verification,
            patch.object(join, "fetch_vendors", side_effect=fetch_fixtures),
        ):
            record = join.assemble_prepared(self.api, IDENTITY, Path(assembly), output)
            self.assertEqual(list(record["qualification"]["targets"]), ["macos-arm64", "linux-x64", "linux-arm64"])
            self.assertFalse(any(path.name.endswith(".exe") for path in (output / "assets").iterdir()))
            self.assertTrue((output / "assets/install.sh").is_file())
            self.assertFalse((output / "assets/install.ps1").exists())
            self.assertNotIn(self.references[target_role("windows-arm64")]["id"], self.api.downloaded)
            self.add_role(join.PREPARED_ROLE, output, 81)
            self.api.jobs.append({**self.api.jobs[0], "name": join.ASSEMBLE_JOB})
            receipt = join.check_prepared(self.api, IDENTITY, self.references[join.PREPARED_ROLE], Path(verification))
        self.assertEqual(receipt["candidate"], self.references[join.PREPARED_ROLE])
        self.assertEqual(receipt["candidateSha256"], sha_file(output / "candidate.json"))
        self.assertEqual(receipt["inventorySha256"], record["inventorySha256"])

    def complete_preparation_run(self):
        names = {row["name"] for row in self.api.jobs}
        completion = {"Assemble prepared delivery", "Independently verify prepared delivery"}
        self.api.jobs.extend({**self.api.jobs[0], "name": name} for name in completion - names)
        self.api.run.update(status="completed", conclusion="success")

    def test_partial_reruns_reuse_successful_producers_candidate_and_qa(self):
        def fetch_fixtures(destination, _targets):
            self.vendor_dir = destination

        def copy_execution(job, attempt):
            copied = {**job, "run_attempt": attempt, "created_at": f"2026-12-17T03:0{attempt}:00Z"}
            self.api.jobs.append(copied)
            return copied

        mac = target_role("macos-arm64")
        old_mac = next(job for job in self.api.jobs if job["name"] == target_job("macos-arm64"))
        old_mac["conclusion"] = "failure"
        with self.assertRaisesRegex(CandidateError, "Required job did not succeed"):
            self.verify()
        self.assertEqual(self.api.downloaded, [])

        assembly = {**IDENTITY, "runAttempt": 5}
        self.api.run["run_attempt"] = 5
        copy_execution(self.api.jobs[0], 5)
        fetched = join.fetch_retained_jar(
            self.api,
            assembly,
            self.references[join.JAR_ROLE],
            self.references[join.LINUX_STAGE],
            self.work / "retained",
        )
        self.assertEqual(fetched["identity"], IDENTITY)
        self.api.jobs.append({**old_mac, "run_attempt": 5, "conclusion": "success"})
        self.add_role(mac, self.folders[mac], 75, attempt=5)

        stage = self.work / "assembly"
        stage.mkdir()
        candidate = self.work / "prepared"
        with patch.object(join, "fetch_vendors", side_effect=fetch_fixtures):
            assembled = join.assemble_prepared(self.api, assembly, stage, candidate)
        self.assertEqual(assembled["qualification"]["identity"], assembly)
        self.assertEqual(assembled["qualification"]["targets"]["macos-arm64"]["service"]["id"], 75)
        self.add_role(join.PREPARED_ROLE, candidate, 81, attempt=5)
        self.api.jobs.append({**self.api.jobs[0], "name": join.ASSEMBLE_JOB, "run_attempt": 5})

        verification = self.work / "verification"
        verification.mkdir()
        qa_ident = {**IDENTITY, "runAttempt": 6}
        self.api.run["run_attempt"] = 6
        assembly_job = next(job for job in self.api.jobs if job["name"] == join.ASSEMBLE_JOB)
        copy_execution(assembly_job, 6)
        with patch.object(join, "fetch_vendors", side_effect=fetch_fixtures):
            receipt = join.check_prepared(self.api, qa_ident, self.references[join.PREPARED_ROLE], verification)
        self.assertEqual(receipt["identity"], qa_ident)
        self.assertEqual(receipt["candidateSha256"], sha_file(candidate / "candidate.json"))
        qa = self.work / "qa-artifact"
        qa.mkdir()
        self.write(qa / "artifact-qa.json", receipt)
        self.add_role(join.PREPARED_QA_ROLE, qa, 82, attempt=6)
        self.complete_preparation_run()
        qa_job = next(job for job in self.api.jobs if job["name"] == "Independently verify prepared delivery")
        qa_job["run_attempt"] = 6

        # A gated Windows retry can advance the overall attempt without replacing either reviewed artifact.
        publication = {**IDENTITY, "runAttempt": 7}
        self.api.run["run_attempt"] = 7
        copied_qa = copy_execution(qa_job, 7)

        def download(output):
            return download_prepared(
                self.api,
                publication,
                81,
                self.references[join.PREPARED_ROLE]["digest"],
                82,
                self.references[join.PREPARED_QA_ROLE]["digest"],
                self.work / output,
            )

        record, manifest = download("publisher")
        self.assertEqual(record["pair"]["identity"], publication)
        self.assertEqual(manifest["identity"], IDENTITY)
        self.assertEqual(record["pair"]["receiptSha256"], sha_file(qa / "artifact-qa.json"))
        with patch.dict(qa_job, {"run_attempt": 4}):
            with self.assertRaisesRegex(CandidateError, "predates its verified inputs"):
                download("qa-before-candidate")
        copied_qa["conclusion"] = "failure"
        with self.assertRaisesRegex(CandidateError, "Required job did not succeed"):
            download("stale-qa")
        self.assertFalse((self.work / "stale-qa").exists())

    def test_successful_three_target_preparation_binds_exact_sealed_candidate_and_qa(self):
        def fetch_fixtures(destination, _targets):
            self.vendor_dir = destination

        candidate = self.work / "prepared"
        staging = self.work / "assembly"
        verification = self.work / "verification"
        staging.mkdir()
        verification.mkdir()
        with patch.object(join, "fetch_vendors", side_effect=fetch_fixtures):
            join.assemble_prepared(self.api, IDENTITY, staging, candidate)
            self.add_role(join.PREPARED_ROLE, candidate, 81)
            self.api.jobs.append({**self.api.jobs[0], "name": join.ASSEMBLE_JOB})
            receipt = join.check_prepared(self.api, IDENTITY, self.references[join.PREPARED_ROLE], verification)
        qa = self.work / "qa-artifact"
        qa.mkdir()
        self.write(qa / "artifact-qa.json", receipt)
        self.add_role(join.PREPARED_QA_ROLE, qa, 82)
        self.complete_preparation_run()

        def download(output):
            return download_prepared(
                self.api,
                IDENTITY,
                81,
                self.references[join.PREPARED_ROLE]["digest"],
                82,
                self.references[join.PREPARED_QA_ROLE]["digest"],
                output,
            )

        reviewed, manifest = download(self.work / "publisher")
        self.assertEqual(reviewed["targets"], ("macos-arm64", "linux-x64", "linux-arm64"))
        self.assertEqual(manifest["identity"], IDENTITY)
        self.assertEqual(reviewed["pair"]["candidateSha256"], sha_file(candidate / "candidate.json"))
        self.assertEqual(reviewed["pair"]["receiptSha256"], sha_file(qa / "artifact-qa.json"))

        self.write(qa / "artifact-qa.json", {**receipt, "candidateSha256": "sha256:" + "a" * 64})
        self.add_role(join.PREPARED_QA_ROLE, qa, 82)
        with self.assertRaisesRegex(CandidateError, "Independent QA binds different prepared bytes"):
            download(self.work / "wrong-qa")
        self.assertFalse((self.work / "wrong-qa/prepared-review.json").exists())

        manifest = candidate / (join.LINUX_STAGE + ".json")
        manifest.write_bytes(manifest.read_bytes() + bytes([10]))
        self.rebind_candidate_inventory(candidate)
        updated = json.loads((candidate / "candidate.json").read_bytes())
        self.write(
            qa / "artifact-qa.json",
            {
                **receipt,
                "candidate": self.references[join.PREPARED_ROLE],
                "candidateSha256": sha_file(candidate / "candidate.json"),
                "inventorySha256": updated["inventorySha256"],
            },
        )
        self.add_role(join.PREPARED_QA_ROLE, qa, 82)
        with self.assertRaisesRegex(CandidateError, "Linux stage manifest changed"):
            download(self.work / "wrong-manifest")
        self.assertFalse((self.work / "wrong-manifest/prepared-review.json").exists())

    def test_synthetic_five_target_candidate_is_rejected_by_publication_gate(self):
        self.candidate_fixture()
        self.complete_preparation_run()
        self.api.downloaded.clear()
        with self.assertRaisesRegex(ValueError, "release targets"):
            download_prepared(
                self.api,
                IDENTITY,
                81,
                self.references[join.PREPARED_ROLE]["digest"],
                82,
                "sha256:" + "a" * 64,
                self.work / "gated",
            )
        self.assertEqual(self.api.downloaded, [81])

    def test_prepare_refuses_moved_main_before_artifact_reads(self):
        self.api.branch["commit"]["sha"] = "9" * 40
        output = self.work / "unexpected-assembly"
        with patch.object(join, "fetch_vendors") as fetch, self.assertRaisesRegex(CandidateError, "Protected main"):
            join.assemble_prepared(self.api, IDENTITY, self.work, output)
        fetch.assert_not_called()
        self.assertEqual(self.api.downloaded, [])
        self.assertFalse(output.exists())

    def test_publication_requires_full_independent_native_acceptance_for_each_selected_target(self):
        targets = ("macos-arm64", "linux-x64", "linux-arm64")
        proof_sha = "sha256:" + "f" * 64
        result = {
            "formatVersion": 2,
            "role": "independent-acceptance",
            "pairSha256": proof_sha,
            "jarSha256": JAR_SHA,
            "status": "PASS",
            "evidenceSha256": proof_sha,
            "nativeSuites": {target: ["A1", "A10", "A2", "A3", "A4", "A5", "A6", "A7", "A9"] for target in targets},
        }
        check = join.independent_acceptance
        check(result, sha_bytes(canonical(result)), proof_sha, JAR_SHA, targets)
        result["nativeSuites"]["linux-arm64"].remove("A9")
        with self.assertRaisesRegex(CandidateError, "native acceptance"):
            check(result, sha_bytes(canonical(result)), proof_sha, JAR_SHA, targets)

    def test_candidate_requires_complete_targets_and_their_exact_assets(self):
        folder = self.candidate_fixture()
        self.assertEqual(len(self.verify_candidate()["qualification"]["targets"]), 5)
        with (
            patch.object(join, "target_receipt", require_complete_target),
            self.assertRaisesRegex(ValueError, "Complete native qualification evidence is unavailable"),
        ):
            self.verify_candidate()
        for name in asset_names(IDENTITY["version"], "linux-arm64"):
            with self.subTest(asset=name):
                path = folder / "assets" / name
                before = path.read_bytes()
                path.write_bytes(bytes([before[0] ^ 1]) + before[1:])
                self.rebind_candidate_inventory(folder)
                with self.assertRaisesRegex(CandidateError, "Joined candidate bytes differ"):
                    self.verify_candidate()
                path.write_bytes(before)
        (folder / "assets/install.sh").write_text("#!/bin/sh\nexit 0\n")
        self.rebind_candidate_inventory(folder)
        with self.assertRaisesRegex(CandidateError, "Joined candidate bytes differ: assets/install.sh"):
            self.verify_candidate()

    def test_linux_lifecycle_checks_raw_order_and_exact_producer_binding(self):
        target = "linux-arm64"
        payload = self.folders[target_role(target)]
        proof = json.loads((payload / join.RECEIPT).read_text())
        retained = json.loads((self.folders[join.JAR_ROLE] / "retained-jar.json").read_text())
        folder = payload / linux_lifecycle.FOLDER
        folder.mkdir()
        stdout = folder / "stdout.log"
        stderr = folder / "stderr.log"
        lines = [linux_lifecycle.PREFIX + step.encode("ascii") for step in linux_lifecycle.STEPS]
        stdout.write_bytes(b"\n".join(lines) + b"\n")
        stderr.write_text("fixture trace\n")
        record = {key: proof[key] for key in ("identity", "target", "archive", "installer", "host")}
        record.update({key: retained[key] for key in ("jar", "linuxStage", "linuxManifestSha256")})
        record.update(
            libc="glibc 2.43",
            image="sha256:" + "c" * 64,
            network="none",
            exit=0,
            stdoutSha256=sha_file(stdout),
            stderrSha256=sha_file(stderr),
        )
        self.write(folder / linux_lifecycle.RECORD, record)
        files, steps = linux_lifecycle.verify_linux_lifecycle(payload, proof, retained)
        self.assertIn(f"{linux_lifecycle.FOLDER}/stderr.log", files)
        self.assertEqual(steps, list(linux_lifecycle.STEPS))
        stdout.write_bytes(b"\n".join(lines[:-1]) + b"\n")
        with self.assertRaisesRegex(CandidateError, "Wrong Linux lifecycle stdout"):
            linux_lifecycle.verify_linux_lifecycle(payload, proof, retained)
        self.write(folder / linux_lifecycle.RECORD, {**record, "stdoutSha256": sha_file(stdout)})
        with self.assertRaisesRegex(CandidateError, "Missing, duplicate or reordered"):
            linux_lifecycle.verify_linux_lifecycle(payload, proof, retained)
        self.write(
            folder / linux_lifecycle.RECORD,
            {**record, "linuxStage": {"id": 42, "digest": retained["linuxStage"]["digest"]}},
        )
        with self.assertRaisesRegex(CandidateError, "differs in linuxStage"):
            linux_lifecycle.verify_linux_lifecycle(payload, proof, retained)

    def test_candidate_windows_bootstrap_binds_both_targets_and_its_own_bytes(self):
        candidate = self.candidate_fixture()
        bootstrap = candidate / "assets/install.ps1"
        rendered = bootstrap.read_text(encoding="ascii")
        self.assertIn(f"{sha_file(bootstrap)[7:]}  install.ps1\n", (candidate / "assets/SHA256SUMS").read_text())
        self.assertNotIn("/releases/latest/", rendered)
        for target in ("windows-x64", "windows-arm64"):
            archive, helper = asset_names(IDENTITY["version"], target)
            for name in (archive, helper):
                path = candidate / "assets" / name
                self.assertIn(
                    f"Url = 'https://github.com/resoltico/GridGrind/releases/download/v0.80.0/{name}'"
                    f"; Bytes = {path.stat().st_size}; Sha256 = '{sha_file(path)[7:]}'",
                    rendered,
                )
        self.verify_candidate()
        bootstrap.write_text(rendered + "\n# different bytes\n")
        self.rebind_candidate_inventory(candidate)
        with self.assertRaisesRegex(CandidateError, "Joined candidate bytes differ: assets/install.ps1"):
            self.verify_candidate()

    def test_candidate_rejects_old_seal_and_wrong_service_role(self):
        folder = self.candidate_fixture()
        self.api.names[81] = role_name(join.PREPARED_ROLE, {**IDENTITY, "runAttempt": 3})
        with self.assertRaisesRegex(CandidateError, "Wrong role, attempt"):
            self.verify_candidate()
        self.api.names[81] = role_name(join.PREPARED_ROLE, IDENTITY)
        artifact = self.api.artifact
        self.api.artifact = lambda ident: {**artifact(ident), "id": 82} if ident == 81 else artifact(ident)
        with self.assertRaisesRegex(CandidateError, "another identifier"):
            self.verify_candidate()
        self.api.artifact = artifact
        self.write(folder / "candidate.json", {"formatVersion": 1, "role": "delivery", "identity": IDENTITY})
        self.add_role(join.PREPARED_ROLE, folder, 81)
        with self.assertRaisesRegex(CandidateError, "Unsupported prepared delivery format"):
            self.verify_candidate()

    def test_candidate_cannot_substitute_or_drop_platform_neutral_files(self):
        candidate = self.candidate_fixture()
        for name in ("assets/gridgrind-0.80.0-sources.tar.gz", "assets/gridgrind-0.80.0.zip", "oci/runtime.oci.tar"):
            with self.subTest(path=name):
                path = candidate / name
                before = path.read_bytes()
                path.write_bytes(bytes([before[0] ^ 1]) + before[1:])
                self.rebind_candidate_inventory(candidate)
                with self.assertRaisesRegex(CandidateError, "Joined candidate bytes differ"):
                    self.verify_candidate()
                path.write_bytes(before)
        (candidate / "oci/source.oci.tar").unlink()
        self.rebind_candidate_inventory(candidate)
        with self.assertRaisesRegex(CandidateError, "Missing or unexpected files in the joined Linux delivery"):
            self.verify_candidate()

    def test_missing_or_foreign_linux_role_refuses_before_native_acceptance(self):
        refs = {role: row for role, row in self.references.items() if role != join.LINUX_STAGE}
        with self.assertRaises(CandidateError):
            self.verify(refs)
        self.assertEqual(self.api.downloaded, [])
        linux = self.folders[join.LINUX_STAGE]
        self.add_role(join.LINUX_STAGE, linux, 77)
        with self.assertRaisesRegex(CandidateError, "names a different Linux delivery service artifact"):
            self.verify()
        self.assertEqual(self.api.downloaded, [8])

    def revise_linux_fixture(self, manifest):
        linux = self.folders[join.LINUX_STAGE]
        path = linux / "linux-stage.json"
        rows = inventory(linux, ("linux-stage.json",))
        manifest.update(inventory=rows, inventorySha256=sha_bytes(canonical(rows)))
        self.write(path, manifest)
        self.add_role(join.LINUX_STAGE, linux, 7)
        stage = self.folders[join.JAR_ROLE]
        retained = stage / "retained-jar.json"
        value = json.loads(retained.read_text())
        value.update(linuxStage=self.references[join.LINUX_STAGE], linuxManifestSha256=sha_file(path))
        self.write(retained, value)
        self.add_role(join.JAR_ROLE, stage, 8)

    def test_rebound_linux_manifest_from_another_attempt_still_refuses(self):
        linux = self.folders[join.LINUX_STAGE]
        manifest = json.loads((linux / "linux-stage.json").read_text())
        manifest["identity"]["runAttempt"] -= 1
        self.revise_linux_fixture(manifest)
        with self.assertRaisesRegex(CandidateError, "Linux delivery belongs to another source or attempt"):
            self.verify()
        self.assertEqual(self.pair_calls, [])

    def test_rebound_linux_manifest_must_prove_both_oci_platforms_used_the_retained_jar(self):
        linux = self.folders[join.LINUX_STAGE]
        proofs = linux / "evidence/runtime-test-bindings.json"
        value = json.loads(proofs.read_text())
        value["linux/arm64"]["jarSha256"] = "sha256:" + "3" * 64
        self.write(proofs, value)
        self.revise_linux_fixture(json.loads((linux / "linux-stage.json").read_text()))
        with self.assertRaisesRegex(CandidateError, "Runtime OCI proof does not bind both tested platforms"):
            self.verify()

    def test_resealed_wrong_oci_role_refuses_before_native_acceptance(self):
        linux = self.folders[join.LINUX_STAGE]
        manifest = json.loads((linux / "linux-stage.json").read_text())
        source = linux / "oci/source.oci.tar"
        runtime = linux / "oci/runtime.oci.tar"
        shutil.copyfile(source, runtime)
        self.revise_linux_fixture(manifest)
        with self.assertRaisesRegex(CandidateError, "Delivered runtime OCI root differs"):
            self.verify()
        self.assertEqual(self.pair_calls, [])

    def replace_oci_fixture(self, role, changes):
        linux = self.folders[join.LINUX_STAGE]
        manifest = json.loads((linux / "linux-stage.json").read_text())
        record = self.oci_fixture(linux, role, changes)
        manifest["oci"][role] = record
        sbom_path = linux / "evidence/oci-source-sbom.json"
        sbom = json.loads(sbom_path.read_text())
        sbom[role + "GraphSha256"] = record["graphSha256"]
        self.write(sbom_path, sbom)
        self.revise_linux_fixture(manifest)

    def test_actual_runtime_payload_must_contain_retained_jar_on_each_platform(self):
        self.replace_oci_fixture("runtime", {"arm64": {"app/gridgrind.jar": b"wrong retained JAR"}})
        with self.assertRaisesRegex(CandidateError, "Runtime OCI JAR differs from the retained JAR for linux/arm64"):
            self.verify()

    def test_runtime_layer_cannot_hide_the_verified_jar(self):
        self.replace_oci_fixture("runtime", {"arm64": {"app/.wh.gridgrind.jar": b""}})
        with self.assertRaisesRegex(CandidateError, "Runtime OCI layer hides or redirects"):
            self.verify()

    def test_actual_source_payload_must_match_each_delivered_asset(self):
        name = source_asset_names(IDENTITY["version"])[0]
        self.replace_oci_fixture("source", {"amd64": {f"sources/{name}": b"wrong source asset"}})
        with self.assertRaisesRegex(CandidateError, "Source image payload changed"):
            self.verify()

    def test_valid_runtime_graph_cannot_masquerade_as_source_mode(self):
        linux = self.folders[join.LINUX_STAGE]
        manifest = json.loads((linux / "linux-stage.json").read_text())
        shutil.copyfile(linux / "oci/runtime.oci.tar", linux / "oci/source.oci.tar")
        manifest["oci"]["source"] = {**manifest["oci"]["runtime"], "path": "oci/source.oci.tar"}
        self.revise_linux_fixture(manifest)
        with self.assertRaisesRegex(CandidateError, "Unexpected OCI index member"):
            self.verify()

    def test_valid_oci_payload_cannot_mask_missing_execution_evidence(self):
        linux = self.folders[join.LINUX_STAGE]
        (linux / "evidence/runtime-arm64-results.tar.gz").unlink()
        self.revise_linux_fixture(json.loads((linux / "linux-stage.json").read_text()))
        with self.assertRaisesRegex(CandidateError, "Missing or oversized portable test archive"):
            self.verify()
        self.assertEqual(self.pair_calls, [])
