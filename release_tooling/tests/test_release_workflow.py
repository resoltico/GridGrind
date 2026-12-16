"""Check orchestration controls whose enforcement lives in the release workflow."""

import contextlib
import io
import json
import re
import textwrap
import unittest
from unittest.mock import patch

from release_tooling import portable_targets
from release_tooling.portable_archive import ROOT


class ReleaseWorkflowTest(unittest.TestCase):
    def setUp(self):
        workflow = (ROOT / ".github/workflows/release.yml").read_text()
        self.header, jobs = workflow.split("\njobs:\n", 1)
        sections = re.split(r"^  ([a-z-]+):\n", jobs, flags=re.MULTILINE)
        self.jobs = dict(zip(sections[1::2], sections[2::2], strict=True))

    def test_release_runs_only_on_explicit_main_dispatch_in_one_concurrency_group(self):
        triggers = self.header.split("\non:\n", 1)[1].split("\npermissions:\n", 1)[0]
        self.assertEqual(re.findall(r"^  ([a-z_]+):", triggers, re.MULTILINE), ["workflow_dispatch"])
        self.assertIn("options: [prepare, publish-prepared]", triggers)
        self.assertIn("\nconcurrency:\n  group: gridgrind-public-release\n  cancel-in-progress: false", self.header)
        for name in ("prepare", "publish"):
            with self.subTest(job=name):
                job = self.jobs[name]
                self.assertLess(
                    job.index('test "$GITHUB_EVENT_NAME" = workflow_dispatch'), job.index("actions/checkout@")
                )
                self.assertLess(job.index('test "$GITHUB_REF" = refs/heads/main'), job.index("actions/checkout@"))
        prepare = self.jobs["prepare"]
        self.assertLess(prepare.index("release_tooling.release_delivery begin"), prepare.index("./check.sh"))

    def test_every_worker_checks_out_only_the_selected_workflow_commit(self):
        for name, job in self.jobs.items():
            with self.subTest(job=name):
                if "uses: ./.github/workflows/windows-native-rehearsal.yml" in job:
                    self.assertIn("source-commit: ${{ github.workflow_sha }}", job)
                    worker = (ROOT / ".github/workflows/windows-native-rehearsal.yml").read_text()
                    self.assertEqual(worker.count("actions/checkout@"), 1)
                    self.assertIn("ref: ${{ inputs.source-commit }}\n          persist-credentials: false", worker)
                    continue
                self.assertEqual(job.count("actions/checkout@"), 1)
                self.assertIn("ref: ${{ github.workflow_sha }}\n          persist-credentials: false", job)

    def test_preparation_artifacts_are_joined_and_independently_verified_in_the_same_read_only_dispatch(self):
        self.assertIn("\npermissions:\n  contents: read\n  actions: read\n", self.header)
        self.assertEqual(
            [name for name, job in self.jobs.items() if re.search(r"^ +\w+: write$", job, re.MULTILINE)], ["publish"]
        )
        self.assertIn("assemble", self.jobs)
        self.assertIn("prepared-qa", self.jobs)
        self.assertIn("if: inputs.operation == 'prepare'", self.jobs["assemble"])
        self.assertIn("needs: [prepare, native]", self.jobs["assemble"])
        self.assertIn("release_tooling.release_targets assemble-prepared", self.jobs["assemble"])
        self.assertIn("if: inputs.operation == 'prepare'", self.jobs["prepared-qa"])
        self.assertIn("needs: assemble", self.jobs["prepared-qa"])
        self.assertIn("release_tooling.release_targets check-prepared", self.jobs["prepared-qa"])
        for flag, metadata in (
            ('--candidate-id "$CANDIDATE_ID"', "CANDIDATE_ID: ${{ needs.assemble.outputs.candidate-id }}"),
            (
                '--candidate-digest "$CANDIDATE_DIGEST"',
                "CANDIDATE_DIGEST: ${{ needs.assemble.outputs.candidate-digest }}",
            ),
        ):
            self.assertIn(flag, self.jobs["prepared-qa"])
            self.assertIn(metadata, self.jobs["prepared-qa"])

    def test_native_producer_plan_refuses_an_ungated_target_without_a_producer(self):
        begin = "python3 -B - <<'PY' >> \"$GITHUB_OUTPUT\"\n"
        body = self.jobs["prepare"].split(begin, 1)[1].split("\n          PY\n", 1)[0]
        plan = compile(textwrap.dedent(body), ".github/workflows/release.yml native producer plan", "exec")
        with contextlib.redirect_stdout(io.StringIO()) as stdout:
            exec(plan, {})
        matrix = json.loads(stdout.getvalue().removeprefix("matrix="))
        self.assertEqual({row["target"] for row in matrix["include"]}, {"linux-x64", "linux-arm64", "macos-arm64"})
        selected = (*portable_targets.publishable_targets(), "windows-x64")
        with (
            patch.object(portable_targets, "publishable_targets", return_value=selected),
            self.assertRaisesRegex(SystemExit, "requires an approved native release producer"),
        ):
            exec(plan, {})

    def test_gated_windows_kits_are_release_prepare_artifacts_outside_publication(self):
        job = self.jobs["gated-windows"]
        self.assertIn("if: inputs.operation == 'prepare'", job)
        self.assertIn("needs: prepare", job)
        self.assertIn("release-version: ${{ inputs.version }}", job)
        for field in ("retained-id", "retained-digest", "linux-id", "linux-digest"):
            self.assertIn(f"${{{{ needs.prepare.outputs.{field} }}}}", job)
        self.assertNotIn("gated-windows", self.jobs["assemble"])
        self.assertNotIn("gated-windows", self.jobs["publish"])
        worker = (ROOT / ".github/workflows/windows-native-rehearsal.yml").read_text()
        self.assertIn("release_tooling.release_targets fetch-jar", worker)
        self.assertIn("gated-windows-desktop-kit-", worker)
        self.assertIn("if: inputs.release-version != ''", worker)

    def test_macos_signature_check_runs_in_native_jobs_and_linux_requires_no_skips(self):
        signature_check = (
            "python3 -B -m unittest -v release_tooling.native_tests.test_macos_installer_build.InstallerSignatureTest"
        )
        self.assertRegex(
            self.jobs["native"],
            r"(?m)^      - name: Verify the native macOS installer signature\n"
            r"        if: runner.os == 'macOS'\n"
            rf"        run: {re.escape(signature_check)}$",
        )
        rehearsal = (ROOT / ".github/workflows/posix-lifecycle-rehearsal.yml").read_text()
        mac_job = rehearsal.split("\n  lifecycle:\n", 1)[1].split("\n  windows:\n", 1)[0]
        self.assertIn("runs-on: macos-15", mac_job)
        self.assertIn(signature_check, mac_job)
        continuous = (ROOT / ".github/workflows/ci.yml").read_text()
        control_tests = "run: python3 -B -m release_tooling.release_delivery control-tests --report "
        self.assertIn(control_tests + '"$RUNNER_TEMP/release-control-tests.log"', continuous)
        self.assertIn(control_tests + "build/release-work/control-tests.log", self.jobs["prepare"])
        discovered = unittest.defaultTestLoader.discover(str(ROOT / "release_tooling/tests"))

        def test_ids(suite):
            for item in suite:
                if isinstance(item, unittest.TestSuite):
                    yield from test_ids(item)
                else:
                    yield item.id()

        self.assertFalse(any("test_macos_signature_identifies_the_installer" in name for name in test_ids(discovered)))

    def test_write_token_reaches_only_one_publisher_with_exact_reviewed_inputs(self):
        publish = self.jobs["publish"]
        self.assertIn("if: inputs.operation == 'publish-prepared'", publish)
        publisher = "python3 -B -m release_tooling.publish_prepared "
        self.assertEqual(sum(job.count(publisher) for job in self.jobs.values()), 1)
        self.assertIn(publisher, publish)
        for argument in (
            '--candidate-id "$CANDIDATE_ID"',
            '--candidate-digest "$CANDIDATE_DIGEST"',
            '--candidate-sha "$CANDIDATE_MANIFEST_SHA256"',
            '--qa-id "$QA_ID"',
            '--qa-digest "$QA_DIGEST"',
            '--receipt-sha "$QA_RECEIPT_SHA256"',
            '--pair-sha "$REVIEWED_PAIR_SHA256"',
            '--acceptance-sha "$INDEPENDENT_ACCEPTANCE_SHA256"',
        ):
            with self.subTest(argument=argument):
                self.assertIn(argument, publish)
        self.assertNotIn("./gradlew", publish)
        self.assertNotIn("docker build", publish)


if __name__ == "__main__":
    unittest.main()
