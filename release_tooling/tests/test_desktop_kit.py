"""Check bounded artifact availability without relaxing identity or digest checks."""

import io
import tempfile
import unittest
import urllib.error
import zipfile
from pathlib import Path
from unittest.mock import Mock, call, patch

from release_tooling.desktop_kit import READ_DELAYS, download_kit
from release_tooling.release_candidate import ArtifactNotVisible, CandidateError, Github, sha_bytes


class DesktopKitVisibilityTest(unittest.TestCase):
    def setUp(self):
        self.temp = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.output = self.temp / "downloaded"
        self.run_id = 40
        self.artifact_id = 7
        zipped = io.BytesIO()
        with zipfile.ZipFile(zipped, "w") as archive:
            archive.writestr("desktop-kit.json", "fixture")
        self.zipped = zipped.getvalue()
        self.digest = sha_bytes(self.zipped)
        self.row = {
            "id": self.artifact_id,
            "name": "windows-desktop-kit-amd64",
            "workflow_run": {"id": self.run_id},
            "digest": self.digest,
            "expired": False,
        }
        self.api = Mock()

    def download(self):
        download_kit(self.api, self.run_id, self.artifact_id, self.digest.removeprefix("sha256:"), self.output)

    def transfer(self, identifier, output, digest):
        self.assertEqual((identifier, digest), (self.artifact_id, self.digest))
        output.write_bytes(self.zipped)

    def test_waits_for_exact_id_and_retries_a_not_yet_visible_payload(self):
        visible = {"artifacts": [self.row]}
        self.api.get.side_effect = [{"artifacts": [{**self.row, "id": 8}]}, visible, visible]

        def delayed_transfer(identifier, output, digest):
            if self.api.download.call_count == 1:
                raise ArtifactNotVisible("yet unavailable")
            self.transfer(identifier, output, digest)

        self.api.download.side_effect = delayed_transfer
        with patch("release_tooling.desktop_kit.time.sleep") as sleep:
            self.download()
        self.assertEqual(sleep.mock_calls, [call(1), call(2)])
        self.assertEqual(
            self.api.get.call_args_list,
            [call("/actions/runs/40/artifacts?per_page=100&page=1")] * 3,
        )
        self.assertEqual(self.api.download.call_count, 2)
        self.assertEqual((self.output / "desktop-kit.json").read_text(), "fixture")

    def test_persistent_absence_exhausts_the_bounded_budget(self):
        self.api.get.return_value = {"artifacts": []}
        with (
            patch("release_tooling.desktop_kit.time.sleep") as sleep,
            self.assertRaisesRegex(CandidateError, "not visible within the read retry budget"),
        ):
            self.download()
        self.assertEqual(self.api.get.call_count, len(READ_DELAYS))
        self.assertEqual(sleep.call_count, len(READ_DELAYS) - 1)
        self.api.download.assert_not_called()
        self.assertFalse(self.output.exists())

    def test_wrong_digest_or_run_is_fatal(self):
        for row, diagnostic in (
            ({**self.row, "digest": "sha256:" + "0" * 64}, "digest differs"),
            ({**self.row, "workflow_run": {"id": 41}}, "belongs to another run"),
        ):
            with self.subTest(diagnostic=diagnostic):
                self.api.reset_mock()
                self.api.get.return_value = {"artifacts": [row]}
                with self.assertRaisesRegex(CandidateError, diagnostic):
                    self.download()
                self.api.get.assert_called_once()
                self.api.download.assert_not_called()
                self.assertFalse(self.output.exists())

    def test_corrupt_payload_is_fatal_even_with_correct_service_metadata(self):
        self.api.get.return_value = {"artifacts": [self.row]}
        self.api.download.side_effect = lambda _, output, __: output.write_bytes(b"corrupt")
        with self.assertRaisesRegex(CandidateError, "transport digest mismatch"):
            self.download()
        self.api.download.assert_called_once()
        self.assertFalse(self.output.exists())

    def test_exact_id_download_classifies_a_pre_transfer_404(self):
        github = Github("fixture/repository", "unused-fixture-token")
        opener = Mock()
        opener.open.side_effect = urllib.error.HTTPError("https://example.test/", 404, "Not Found", {}, None)
        with (
            patch("release_tooling.release_candidate.urllib.request.build_opener", return_value=opener),
            self.assertRaises(ArtifactNotVisible),
        ):
            github.download(self.artifact_id, self.output, self.digest)
        self.assertFalse(self.output.exists())


if __name__ == "__main__":
    unittest.main()
