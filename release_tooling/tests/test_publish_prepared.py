"""Prove the publisher refuses unreviewed inputs before any mutation."""

import contextlib
import hashlib
import json
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from release_tooling import publish_prepared as publisher
from release_tooling.release_candidate import (
    CandidateError,
    inventory,
    platform_neutral_asset_names,
    sha_bytes,
    sha_file,
    write_json,
)

VERSION = "1.2.3"
COMMIT = "1" * 40
D = "sha256:" + "2" * 64
Q = "sha256:" + "3" * 64
PORTABLE = (
    "gridgrind-1.2.3-macos-arm64.tar.gz",
    "gridgrind-1.2.3-linux-x64.tar.gz",
    "gridgrind-1.2.3-linux-arm64.tar.gz",
    "install-gridgrind-macos-arm64",
    "install-gridgrind-linux-x64",
    "install-gridgrind-linux-arm64",
    "install.sh",
)
TARGETS = ("macos-arm64", "linux-x64", "linux-arm64")
IDENTITY = {"sourceCommit": COMMIT, "workflowCommit": COMMIT, "version": VERSION}


class PublisherSafetyTest(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.assets = self.root / "delivery/assets"
        self.assets.mkdir(parents=True)
        for name in sorted(platform_neutral_asset_names(VERSION) | set(PORTABLE)):
            if name != "SHA256SUMS":
                (self.assets / name).write_bytes(b"{}" if name.endswith(".manifest.json") else name.encode())
        self.make_checksums()
        evidence = self.root / "delivery/evidence"
        evidence.mkdir()
        (evidence / "runtime-components.json").write_text('{"components": []}')
        (evidence.parent / "release-notes.md").write_text("Verified notes.\n")

        self.api = mock.Mock()
        self.api.get.return_value = {"protected": True, "commit": {"sha": COMMIT}}
        self.api.api.request.side_effect = self.read_service
        candidate = self.assets.parent / "candidate.json"
        write_json(candidate, {"inventory": inventory(self.assets.parent)})
        self.record = {
            "pair": {"candidateSha256": sha_file(candidate), "receiptSha256": Q},
            "pairSha256": sha_bytes(b"synthetic reviewed pair"),
            "targets": TARGETS,
        }
        self.manifest = {
            "inputHashes": [],
            "oci": {role: {"root": D, "graphSha256": Q, "path": f"oci/{role}.tar"} for role in ("runtime", "source")},
        }
        self.tag_commit = None
        self.args = SimpleNamespace(
            version=VERSION,
            source=COMMIT,
            run_id=13,
            attempt=2,
            candidate_id=31,
            candidate_digest=D,
            candidate_sha=self.record["pair"]["candidateSha256"],
            qa_id=32,
            qa_digest=Q,
            receipt_sha=Q,
            pair_sha=self.record["pairSha256"],
            acceptance_sha=D,
            download=self.root,
            client=self.root / "pinned-client",
        )
        self.enterContext(
            mock.patch.dict(
                os.environ,
                {
                    "GITHUB_REPOSITORY": "synthetic/GridGrind",
                    "GH_TOKEN": "synthetic-token",
                    "GITHUB_EVENT_NAME": "workflow_dispatch",
                    "GITHUB_REF": "refs/heads/main",
                    "RELEASE_WORKFLOW_COMMIT": COMMIT,
                    "INDEPENDENT_ACCEPTANCE": json.dumps({"fixture": "approval checked independently"}),
                },
            )
        )
        self.service = self.enterContext(mock.patch.object(publisher, "Github", return_value=self.api))
        self.enterContext(mock.patch.object(publisher, "expected_identity", return_value=IDENTITY))
        self.download = self.enterContext(
            mock.patch.object(publisher, "download_prepared", return_value=(self.record, self.manifest))
        )
        self.approve = self.enterContext(mock.patch.object(publisher, "independent_acceptance"))
        self.enterContext(mock.patch.object(publisher, "tracked", return_value=[]))
        self.enterContext(mock.patch.object(publisher, "working_input_hashes", return_value=[]))
        self.enterContext(mock.patch.object(publisher, "source_projection"))
        self.enterContext(mock.patch.object(publisher, "verify_archive"))
        self.enterContext(mock.patch.object(publisher, "unpack"))
        self.enterContext(
            mock.patch.object(
                publisher,
                "inspect",
                return_value={"graph": {"root": {"digest": D}}, "graphSha256": Q},
            )
        )
        self.enterContext(mock.patch.object(publisher, "check_sbom"))
        self.enterContext(mock.patch.object(publisher, "source_payload"))
        self.login = self.enterContext(
            mock.patch.object(publisher.subprocess, "run", side_effect=AssertionError("attempted CLI mutation"))
        )
        self.registry = self.enterContext(
            mock.patch.object(publisher, "Ghcr", side_effect=AssertionError("attempted registry access"))
        )

    def make_checksums(self):
        (self.assets / "SHA256SUMS").write_text(
            "".join(
                hashlib.sha256(path.read_bytes()).hexdigest() + "  " + path.name + "\n"
                for path in sorted(self.assets.iterdir())
                if path.name != "SHA256SUMS"
            )
        )

    def read_service(self, method, route, body=None):
        self.assertEqual("GET", method)
        if route == "/git/ref/tags/v" + VERSION:
            if self.tag_commit is None:
                raise publisher.github_release.ApiError(404)
            return {"object": {"type": "commit", "sha": self.tag_commit}}
        if route == "/releases/tags/v" + VERSION:
            raise publisher.github_release.ApiError(404)
        if route == "/releases?per_page=100&page=1":
            return []
        raise AssertionError(f"Unexpected fake API route {route}")

    def assert_no_mutations(self):
        self.api.mutate.assert_not_called()
        self.registry.assert_not_called()
        self.login.assert_not_called()

    def test_move_or_unprotect_main_rejects_before_downloading_candidate(self):
        for branch in (
            {"protected": True, "commit": {"sha": "9" * 40}},
            {"protected": False, "commit": {"sha": COMMIT}},
        ):
            with self.subTest(branch=branch):
                self.api.get.return_value = branch
                with self.assertRaisesRegex(CandidateError, "Main moved or lost protection"):
                    publisher.publish(self.args)
                self.download.assert_not_called()
                self.assert_no_mutations()

    def test_non_dispatch_workflow_refuses_before_service_calls(self):
        with mock.patch.dict(os.environ, {"GITHUB_EVENT_NAME": "push"}):
            with self.assertRaisesRegex(CandidateError, "reviewed main workflow"):
                publisher.publish(self.args)
        self.service.assert_not_called()
        self.assert_no_mutations()

    def test_changed_reviewed_asset_refuses_before_any_service_mutation(self):
        (self.assets / "install-gridgrind-linux-arm64").write_bytes(b"unreviewed installer")
        with self.assertRaisesRegex(CandidateError, "Release checksums"):
            publisher.publish(self.args)
        self.assert_no_mutations()

    def test_changed_reviewed_asset_refuses_with_recomputed_checksums(self):
        (self.assets / "install-gridgrind-linux-arm64").write_bytes(b"unreviewed installer")
        self.make_checksums()
        with self.assertRaisesRegex(CandidateError, "sealed candidate inventory"):
            publisher.publish(self.args)
        self.assert_no_mutations()

    def test_windows_target_refuses_before_acceptance_and_tag_preflight(self):
        self.record["targets"] = (*TARGETS, "windows-x64")
        with self.assertRaisesRegex(CandidateError, "publication targets"):
            publisher.publish(self.args)
        self.approve.assert_not_called()
        self.api.api.request.assert_not_called()
        self.assert_no_mutations()

    def test_existing_unmatched_tag_refuses_before_registry_login(self):
        self.tag_commit = "f" * 40
        with self.assertRaisesRegex(publisher.github_release.PublicationError, "verified commit"):
            publisher.publish(self.args)
        self.api.api.request.assert_any_call("GET", "/git/ref/tags/v" + VERSION)
        self.assert_no_mutations()

    def test_ambiguous_tag_create_confirms_exact_state_without_retry(self):
        release = publisher.github_release.Publication(
            self.api.api, "synthetic/GridGrind", VERSION, COMMIT, "Verified notes.\n", ()
        )

        def applied(*_):
            self.tag_commit = COMMIT
            raise publisher.github_release.ApiError(503, "POST")

        self.api.mutate.side_effect = applied
        observations = []
        publisher.ensure_tag(self.api, release, IDENTITY, observations.append)
        self.api.mutate.assert_called_once_with("POST", "/git/refs", {"ref": "refs/tags/v" + VERSION, "sha": COMMIT})
        self.assertEqual("state-confirmed", observations[0]["outcome"])
        self.assertEqual(503, observations[0]["requestError"]["httpStatus"])

    def test_prepared_publication_mutates_only_the_reviewed_three_target_delivery(self):
        phases = []
        self.registry.side_effect = None
        self.registry.return_value.tag.return_value = None
        self.login.side_effect = None
        self.login.return_value.returncode = 0

        def create_tag(*_):
            phases.append("tag")
            self.tag_commit = COMMIT

        def validate_tag():
            if self.tag_commit is None:
                raise publisher.github_release.ApiError(404)

        def record_copy(*args):
            phases.append(args[4])
            return D

        self.api.mutate.side_effect = create_tag
        release = mock.Mock()
        release.preflight.return_value = None
        release.validate_tag.side_effect = validate_tag
        release.run.side_effect = phases.append
        with (
            contextlib.chdir(self.root),
            mock.patch.dict(
                os.environ,
                {
                    "GITHUB_ACTOR": "synthetic-actor",
                    "REGCTL_CONFIG": str(self.root / "private/regctl.json"),
                    "RUNNER_TEMP": str(self.root),
                },
            ),
            mock.patch.object(publisher.github_release, "Publication", return_value=release) as publication,
            mock.patch.object(publisher, "public_assets") as anonymously_checked,
            mock.patch.object(publisher, "anonymous_source_image"),
            mock.patch.object(publisher, "promote", side_effect=record_copy),
            mock.patch.object(publisher.verify_container_release, "Registry"),
            mock.patch.object(publisher.verify_container_release, "verify"),
            mock.patch.object(publisher, "command"),
            mock.patch.object(publisher, "point_latest"),
        ):
            publisher.publish(self.args)
        approval = self.approve.call_args.args
        self.assertEqual(TARGETS, approval[-1])
        self.assertEqual(["tag", "prepare", "expose", VERSION + "-sources", VERSION, "finalize"], phases)
        self.api.mutate.assert_called_once()
        assets = publication.call_args.args[-1]
        self.assertEqual(platform_neutral_asset_names(VERSION) | set(PORTABLE), {asset.name for asset in assets})
        self.assertTrue(set(PORTABLE).issubset({asset.name for asset in anonymously_checked.call_args.args[-1]}))
        receipt = json.loads((self.root / "build/publication-receipt.json").read_text())
        self.assertEqual("PUBLISHED_AND_VERIFIED", receipt["status"])
        self.assertEqual(list(TARGETS), receipt["targets"])

    def test_release_asset_selection_contains_exact_three_ungated_targets(self):
        assets = publisher.assets_for(self.assets.parent, VERSION, TARGETS, self.args.candidate_sha)
        self.assertEqual(
            {asset.name for asset in assets},
            platform_neutral_asset_names(VERSION) | set(PORTABLE),
        )
