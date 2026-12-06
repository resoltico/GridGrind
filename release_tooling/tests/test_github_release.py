"""Pure publication-state fixtures: never contact GitHub or upload files."""

import copy
import io
import tempfile
import unittest
import urllib.error
from pathlib import Path
from unittest import mock

from release_tooling import github_release as publication

COMMIT = "1" * 40
NOTES = "Reviewed release summary.\n"
DIGEST = "sha256:ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
ASSET = publication.Asset(Path("/fixture/gridgrind.jar"), "gridgrind.jar", 3, DIGEST)


def release(draft=True, prerelease=True, body=NOTES):
    return {
        "id": 7,
        "tag_name": "v0.77.0",
        "draft": draft,
        "prerelease": prerelease,
        "body": body,
        "target_commitish": COMMIT,
        "name": "GridGrind 0.77.0",
    }


def remote_asset():
    return {"name": ASSET.name, "size": ASSET.size, "digest": ASSET.digest, "state": "uploaded"}


class Api:
    def __init__(self, current=None, assets=None):
        self.current = current
        self.assets = ([remote_asset()] if current is not None else []) if assets is None else assets
        self.mutations = []
        self.sha = COMMIT
        self.lookup_error = None
        self.annotated = False
        self.list_pages = None
        self.list_error = None
        self.reads = []

    def request(self, method, route, body=None):
        if method == "GET":
            self.reads.append(route)
            if route.startswith("/git/ref/tags/"):
                return {"object": {"type": "tag" if self.annotated else "commit", "sha": self.sha}}
            if route.startswith("/git/tags/"):
                return {"object": {"type": "commit", "sha": COMMIT}}
            if route.startswith("/releases/tags/"):
                if self.lookup_error:
                    raise publication.ApiError(self.lookup_error)
                if self.current is None or self.current["draft"]:
                    raise publication.ApiError(404)
                return copy.deepcopy(self.current)
            if route.startswith("/releases?per_page=100&page="):
                if self.list_error:
                    raise publication.ApiError(self.list_error)
                page = int(route.rsplit("=", 1)[1])
                if self.list_pages is not None:
                    return copy.deepcopy(self.list_pages.get(page, []))
                return [] if self.current is None else [copy.deepcopy(self.current)]
            if self.current is not None and route.startswith("/releases/%s/assets?" % self.current["id"]):
                return copy.deepcopy(self.assets)
            if route == "/releases/latest":
                return copy.deepcopy(self.current)
        self.mutations.append((method, route, body))
        if method == "POST" and route == "/releases":
            self.current = {"id": 7, **body}
        elif method == "PATCH" and self.current is not None and route == "/releases/" + str(self.current["id"]):
            self.current.update(body)
            # Observed GitHub draft behavior: an omitted tag resets its identity.
            self.current["tag_name"] = body.get("tag_name", "untagged-fixture")
        else:
            raise AssertionError("Unexpected fixture request: " + method + " " + route)
        return copy.deepcopy(self.current)


class PublicationTest(unittest.TestCase):
    def helper(self, api):
        self.uploads = []

        def upload(repo, tag, assets):
            self.assertTrue(api.current["draft"], "Only draft assets may be added")
            self.uploads.append((repo, tag))
            api.assets = [remote_asset()]

        return publication.Publication(api, "owner/GridGrind", "0.77.0", COMMIT, NOTES, (ASSET,), upload)

    def test_prepare_creates_verified_draft(self):
        api = Api()
        self.helper(api).run("prepare")
        self.assertTrue(api.current["draft"])
        self.assertTrue(api.current["prerelease"])
        self.assertEqual("false", api.current["make_latest"])
        self.assertEqual([("owner/GridGrind", "v0.77.0")], self.uploads)

    def test_prepare_resumes_matching_draft_without_reuploading_assets(self):
        api = Api(release(body="outdated"), [remote_asset()])
        self.helper(api).run("prepare")
        self.assertEqual(NOTES, api.current["body"])
        self.assertTrue(api.current["draft"])
        self.assertEqual([], self.uploads)

    def test_tag_404_finds_existing_listed_draft_and_does_not_create_again(self):
        current = release(body="")
        current["id"] = 426403460
        api = Api(current, [])
        self.helper(api).run("prepare")
        self.assertEqual(426403460, api.current["id"])
        self.assertTrue(api.current["draft"])
        self.assertEqual(NOTES, api.current["body"])
        self.assertIn("/releases?per_page=100&page=1", api.reads)
        self.assertFalse(any(method == "POST" for method, _, _ in api.mutations))
        self.assertEqual(1, len(self.uploads))

    def test_duplicate_matching_drafts_across_pages_abort_before_mutation(self):
        api = Api()
        first = release()
        second = {**release(), "id": 8}
        unrelated = [{**release(), "id": number, "tag_name": "unrelated-" + str(number)} for number in range(10, 109)]
        api.list_pages = {1: unrelated + [first], 2: [second]}
        with self.assertRaisesRegex(publication.PublicationError, "Multiple GitHub releases"):
            self.helper(api).run("prepare")
        self.assertEqual([], api.mutations)
        self.assertEqual([], self.uploads)

    def test_duplicate_paginated_release_id_aborts(self):
        api = Api()
        page = [{**release(), "id": number, "tag_name": "unrelated-" + str(number)} for number in range(10, 110)]
        api.list_pages = {1: page, 2: [page[0]]}
        with self.assertRaisesRegex(publication.PublicationError, "duplicate IDs"):
            self.helper(api).run("prepare")
        self.assertEqual([], api.mutations)

    def test_invalid_list_pages_or_release_identity_abort(self):
        for invalid in (
            {"message": "not a page"},
            [release()] * 101,
            [{"id": 7}],
            [{**release(), "id": True}],
            [{**release(), "draft": "true"}],
        ):
            api = Api()
            api.list_pages = {1: invalid}
            with self.assertRaises(publication.PublicationError):
                self.helper(api).run("prepare")
            self.assertEqual([], api.mutations)

    def test_release_list_errors_do_not_prove_absence(self):
        for status in (403, 404, 500):
            api = Api()
            api.list_error = status
            with self.assertRaises(publication.ApiError):
                self.helper(api).run("prepare")
            self.assertEqual([], api.mutations)

    def test_complete_absent_list_allows_creation_and_then_finds_new_draft(self):
        api = Api()
        self.helper(api).run("prepare")
        self.assertEqual(1, sum(method == "POST" for method, _, _ in api.mutations))
        self.assertTrue(api.current["draft"])
        self.assertGreaterEqual(api.reads.count("/releases?per_page=100&page=1"), 2)

    def test_every_patch_sends_complete_explicit_identity_and_desired_state(self):
        api = Api()
        helper = self.helper(api)
        for stage in ("prepare", "expose", "finalize"):
            helper.run(stage)
        patches = [body for method, _, body in api.mutations if method == "PATCH"]
        self.assertEqual(3, len(patches))
        for body, state in zip(patches, ((True, True, "false"), (False, True, "false"), (False, False, "true"))):
            self.assertEqual(
                {
                    "tag_name": "v0.77.0",
                    "target_commitish": COMMIT,
                    "name": "GridGrind 0.77.0",
                    "body": NOTES,
                    "draft": state[0],
                    "prerelease": state[1],
                    "make_latest": state[2],
                },
                body,
            )
        self.assertEqual("v0.77.0", api.current["tag_name"])

    def test_fixture_reproduces_observed_missing_tag_reset(self):
        api = Api(release())
        api.request("PATCH", "/releases/7", {"name": "GridGrind 0.77.0"})
        self.assertEqual("untagged-fixture", api.current["tag_name"])

    def test_wrong_tag_commit_prevents_every_mutation(self):
        api = Api()
        api.sha = "2" * 40
        with self.assertRaisesRegex(publication.PublicationError, "verified commit"):
            self.helper(api).run("prepare")
        self.assertEqual([], api.mutations)
        self.assertEqual([], self.uploads)

    def test_annotated_tag_is_peeled(self):
        api = Api()
        api.annotated = True
        self.helper(api).run("prepare")
        self.assertTrue(api.current["draft"])

    def test_public_prerelease_is_read_only_when_resuming_prepare_or_expose(self):
        api = Api(release(draft=False))
        helper = self.helper(api)
        helper.run("prepare")
        helper.run("expose")
        self.assertEqual([], api.mutations)
        self.assertEqual([], self.uploads)

    def test_public_prerelease_mismatch_never_overwrites_assets_or_notes(self):
        for current, assets in ((release(False, body="changed"), [remote_asset()]), (release(False), [])):
            api = Api(current, assets)
            with self.assertRaises(publication.PublicationError):
                self.helper(api).run("prepare")
            self.assertEqual([], api.mutations)
            self.assertEqual([], self.uploads)

    def test_missing_remote_digest_is_not_accepted(self):
        asset = remote_asset()
        del asset["digest"]
        api = Api(release(False), [asset])
        with self.assertRaisesRegex(publication.PublicationError, "digest"):
            self.helper(api).run("expose")
        self.assertEqual([], api.mutations)

    def test_expose_publishes_only_verified_prerelease_not_latest(self):
        api = Api(release())
        self.helper(api).run("expose")
        self.assertFalse(api.current["draft"])
        self.assertTrue(api.current["prerelease"])
        self.assertEqual("false", api.current["make_latest"])
        self.assertEqual([], self.uploads)

    def test_finalize_requires_previously_exposed_sources(self):
        for current in (None, release()):
            api = Api(current)
            with self.assertRaises(publication.PublicationError):
                self.helper(api).run("finalize")
            self.assertEqual([], api.mutations)

    def test_finalize_promotes_verified_prerelease_to_latest(self):
        api = Api(release(False))
        self.helper(api).run("finalize")
        self.assertFalse(api.current["draft"])
        self.assertFalse(api.current["prerelease"])
        self.assertEqual("true", api.current["make_latest"])
        self.assertEqual([], self.uploads)

    def test_existing_stable_release_always_aborts_read_only(self):
        for stage in ("prepare", "expose", "finalize"):
            api = Api(release(False, False))
            with self.assertRaisesRegex(publication.PublicationError, "manual postflight"):
                self.helper(api).run(stage)
            self.assertEqual([], api.mutations)
            self.assertEqual([], self.uploads)

    def test_api_error_is_not_mistaken_for_absence(self):
        api = Api()
        api.lookup_error = 500
        with self.assertRaises(publication.ApiError):
            self.helper(api).run("prepare")
        self.assertEqual([], api.mutations)

    def test_local_asset_digest_is_independent_of_remote_metadata(self):
        with tempfile.TemporaryDirectory(prefix="gridgrind-release-assets-") as directory:
            path = Path(directory) / "gridgrind.jar"
            path.write_bytes(b"abc")
            assets = publication.local_assets([str(path)])
            self.assertEqual(DIGEST, assets[0].digest)
            self.assertEqual(3, assets[0].size)

    def test_cli_upload_preserves_existing_names_and_refuses_changed_local_bytes(self):
        with tempfile.TemporaryDirectory() as work:
            path = Path(work) / "gridgrind.jar"
            path.write_bytes(b"abc")
            assets = publication.local_assets((path,))
            with mock.patch.object(publication, "tool_write") as transfer:
                publication.upload("synthetic/GridGrind", "v0.77.0", assets)
                self.assertEqual(
                    ["gh", "release", "upload", "v0.77.0", "--repo", "synthetic/GridGrind", str(path.resolve())],
                    transfer.call_args.args[0],
                )
                path.write_bytes(b"changed")
                with self.assertRaisesRegex(publication.PublicationError, "asset bytes changed"):
                    publication.upload("synthetic/GridGrind", "v0.77.0", assets)
                transfer.assert_called_once()

    def test_http_retries_get_only_never_ambiguous_mutations(self):
        for method, expected_calls in (("GET", 3), ("POST", 1), ("PATCH", 1)):
            api = publication.Github("owner/GridGrind", "fixture-token")
            api.opener = mock.Mock()
            api.opener.open.side_effect = [
                urllib.error.HTTPError("https://api.github.com/fixture", 503, "unavailable", {}, io.BytesIO(b"{}"))
                for _ in range(expected_calls)
            ]
            with mock.patch.object(publication.time, "sleep"), self.assertRaises(publication.ApiError):
                api.request(method, "/releases", None if method == "GET" else {})
            self.assertEqual(expected_calls, api.opener.open.call_count)

    def test_mismatched_draft_asset_is_never_overwritten(self):
        for changed in (
            {**remote_asset(), "digest": "sha256:" + "f" * 64},
            {**remote_asset(), "size": ASSET.size + 1},
            {**remote_asset(), "state": "starter"},
        ):
            with self.subTest(asset=changed):
                api = Api(release(), [changed])
                with self.assertRaisesRegex(publication.PublicationError, "asset differs"):
                    self.helper(api).run("prepare")
                self.assertEqual([], api.mutations)
                self.assertEqual([], self.uploads)
                self.assertEqual([changed], api.assets)

    def test_matching_partial_draft_uploads_only_missing_names(self):
        api = Api(release())
        missing = publication.Asset(
            Path("/fixture/install-gridgrind-linux-x64"), "install-gridgrind-linux-x64", 0, DIGEST
        )
        uploaded = []

        def upload(_repo, _tag, assets):
            uploaded.extend(assets)
            for asset in assets:
                if asset == missing:
                    api.assets.append(
                        {"name": asset.name, "size": asset.size, "digest": asset.digest, "state": "uploaded"}
                    )

        helper = publication.Publication(api, "owner/GridGrind", "0.77.0", COMMIT, NOTES, (ASSET, missing), upload)
        helper.run("prepare")
        self.assertEqual([missing], uploaded)
        self.assertEqual(remote_asset(), api.assets[0])

    def test_unexpected_draft_assets_require_review(self):
        api = Api(release(), [{"name": "unexpected.zip"}])
        with self.assertRaisesRegex(publication.PublicationError, "unexpected assets"):
            self.helper(api).run("prepare")
        self.assertEqual([], api.mutations)
        self.assertEqual([], self.uploads)


if __name__ == "__main__":
    unittest.main()


class PublicationConfirmationTest(unittest.TestCase):
    """Owner transitions distinguish their exact prior state from contradictions."""

    helper = PublicationTest.helper

    def setUp(self):
        patcher = mock.patch("release_tooling.release_confirmation.time.sleep")
        self.sleep = patcher.start()
        self.addCleanup(patcher.stop)

    def test_update_expose_finalize_ack_lag_and_lost_response(self):
        for stage in ("prepare", "expose", "finalize"):
            for fault in ("lag", "lost"):
                with self.subTest(stage=stage, fault=fault):
                    api = Api(release(draft=stage != "finalize", body="old" if stage == "prepare" else NOTES))
                    helper = self.helper(api)
                    records = []
                    helper.recorder = records.append
                    request = api.request
                    normal_release = helper.release
                    pending = []

                    def call(method, route, body=None):
                        prior = copy.deepcopy(api.current)
                        result = request(method, route, body)
                        if method == "PATCH":
                            if fault == "lag":
                                pending.append(prior)
                            else:
                                raise publication.PublicationError(
                                    "Lost response", uncertain=True, category="transport"
                                )
                        return result

                    def observed():
                        return pending.pop(0) if pending else normal_release()

                    api.request = call
                    helper.release = observed
                    helper.run(stage)
                    self.assertEqual(1, sum(method == "PATCH" for method, _, _ in api.mutations))
                    first = records[0]
                    self.assertEqual("state-confirmed", first["outcome"])
                    if fault == "lag":
                        self.assertEqual("pending", first["observations"][0]["result"])
                    else:
                        self.assertEqual("transport", first["requestError"]["category"])

    def test_applied_upload_late_error_confirms_exact_assets_once(self):
        api = Api(release(), [])
        helper = self.helper(api)
        uploads = helper.uploader
        records = []
        helper.recorder = records.append

        def upload(*args):
            uploads(*args)
            raise publication.PublicationError("Lost upload response", uncertain=True, category="transport")

        helper.uploader = upload
        helper.run("prepare")
        self.assertEqual(1, len(self.uploads))
        self.assertEqual("failed", records[-1]["request"])
        self.assertEqual("state-confirmed", records[-1]["outcome"])

    def test_foreign_assets_on_prior_transition_state_refuse_immediately(self):
        api = Api(release())
        helper = self.helper(api)
        normal = helper.release
        request = api.request
        pending = []

        def call(method, route, body=None):
            before = copy.deepcopy(api.current)
            value = request(method, route, body)
            if method == "PATCH":
                pending.append(before)
                api.assets.append({**remote_asset(), "name": "foreign.bin"})
            return value

        api.request = call
        helper.release = lambda: pending.pop(0) if pending else normal()
        with self.assertRaisesRegex(publication.PublicationError, "asset names"):
            helper.run("expose")
        self.sleep.assert_not_called()
        self.assertEqual(1, len(api.mutations))

    def test_foreign_draft_target_is_rejected_before_any_mutation(self):
        api = Api({**release(), "target_commitish": "9" * 40})
        with self.assertRaisesRegex(publication.PublicationError, "target"):
            self.helper(api).run("prepare")
        self.assertEqual([], api.mutations)

    def test_boolean_asset_size_cannot_confirm_zero_or_one_byte_upload(self):
        for size in (0, 1):
            with self.subTest(size=size):
                api = Api(release(), [])
                calls = []
                asset = publication.Asset(Path("/synthetic"), "synthetic", size, DIGEST)

                def upload(*_):
                    calls.append(True)
                    api.assets = [{"name": asset.name, "size": bool(size), "digest": DIGEST, "state": "uploaded"}]

                helper = publication.Publication(api, "owner/GridGrind", "0.77.0", COMMIT, NOTES, (asset,), upload)
                with self.assertRaisesRegex(publication.PublicationError, "asset differs"):
                    helper.run("prepare")
                self.assertEqual([True], calls)
                with self.assertRaisesRegex(publication.PublicationError, "digest, size"):
                    helper.verify(api.current, "draft")
