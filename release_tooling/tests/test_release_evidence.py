"""Verify that release counts must be backed by executed evidence."""

import contextlib
import io
import sys
import tarfile
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from release_tooling import release_delivery as delivery
from release_tooling.release_candidate import CandidateError

PASSING_TESTCASE = '<testcase classname="FixtureTest" name="test()"/>'
PASSING_SUITE = (
    '<testsuite name="FixtureTest" tests="1" failures="0" errors="0" skipped="0">' + PASSING_TESTCASE + "</testsuite>"
)
FUZZ_ACTIVITY = (
    "> Task :fuzz\nActive JQF harness: protocol-request\n"
    "Active JQF JVM: 27.0.1.1+4 (Eclipse Temurin)\n"
    "Verified JQF instrumentation: /work/jqf-instrument.jar\n"
    "[INFO] Instrumenting: dev/erst/gridgrind/json/intake/Request... Done!\n"
)
FUZZ_SUMMARY = "JQF completed 3 trials; seeds executed=2/2; product coverage probes=13"
PASSING_MUTATIONS = """<?xml version="1.0" encoding="UTF-8"?>
<mutations partial="true">
  <mutation detected="true" status="KILLED" numberOfTestsRun="1">
    <sourceFile>RgbHex.java</sourceFile>
    <mutatedClass>dev.erst.gridgrind.core.vocabulary.RgbHex</mutatedClass>
    <mutatedMethod>&lt;init&gt;</mutatedMethod>
    <methodDescription>(Ljava/lang/String;)V</methodDescription>
    <lineNumber>9</lineNumber>
    <mutator>org.pitest.mutationtest.engine.gregor.mutators.NegateConditionalsMutator</mutator>
    <indexes><index>16</index></indexes>
    <blocks><block>3</block></blocks>
    <killingTest>dev.erst.gridgrind.core.vocabulary.RgbHexTest.[engine:junit-jupiter]/[class:dev.erst.gridgrind.core.vocabulary.RgbHexTest]/[method:normalizesAndValidatesRgbLiterals()]</killingTest>
    <description>negated conditional</description>
  </mutation>
</mutations>
"""


class ReleaseEvidenceTest(unittest.TestCase):
    def setUp(self):
        self.payload = Path(self.enterContext(tempfile.TemporaryDirectory()))

    def write(self, name, contents):
        path = self.payload / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(contents, encoding="utf-8", newline="\n")
        return path

    def write_reports(self, path, names):
        data = PASSING_SUITE.encode("utf-8")
        with tarfile.open(path, "w:gz") as archive:
            for name in names:
                report = tarfile.TarInfo(name)
                report.size = len(data)
                archive.addfile(report, io.BytesIO(data))

    def test_junit_totals_are_derived_from_actual_testcases(self):
        self.write("TEST-fixture.xml", PASSING_SUITE)
        self.assertEqual(delivery.xml_counts(self.payload), {"tests": 1, "failures": 0, "errors": 0, "skipped": 0})

        rejected = {
            "no testcases": PASSING_SUITE.replace(PASSING_TESTCASE, ""),
            "invented root": '<not-a-suite tests="309"/>',
            "concealed skip": PASSING_SUITE.replace(
                PASSING_TESTCASE, '<testcase classname="FixtureTest" name="test()"><skipped/></testcase>'
            ),
            "concealed failure": PASSING_SUITE.replace(
                PASSING_TESTCASE, '<testcase classname="FixtureTest" name="test()"><failure/></testcase>'
            ),
            "mismatched total": PASSING_SUITE.replace('tests="1"', 'tests="2"'),
        }
        for label, xml in rejected.items():
            with self.subTest(label=label), self.assertRaises(CandidateError):
                self.write("TEST-fixture.xml", xml)
                delivery.xml_counts(self.payload)

    def test_junit_skips_cannot_be_cancelled_by_another_report(self):
        self.write("TEST-first.xml", PASSING_SUITE)
        self.write("TEST-second.xml", PASSING_SUITE.replace("FixtureTest", "AnotherTest"))
        self.assertEqual(delivery.xml_counts(self.payload)["tests"], 2)

        self.write(
            "TEST-first.xml",
            PASSING_SUITE.replace('skipped="0"', 'skipped="1"').replace(
                PASSING_TESTCASE, '<testcase classname="FixtureTest" name="test()"><skipped/></testcase>'
            ),
        )
        self.write("TEST-second.xml", PASSING_SUITE.replace('skipped="0"', 'skipped="-1"'))
        with self.assertRaises(CandidateError):
            delivery.xml_counts(self.payload)

    def test_fuzz_log_requires_generated_trials_and_expected_seed_coverage(self):
        def verify(summary, observations=FUZZ_ACTIVITY):
            log = self.write("active-fuzz.log", f"{observations}{summary}\n\nBUILD SUCCESSFUL in 1s\n")
            return delivery.verify_fuzz_log(log, 2, 5)

        self.assertEqual(verify(FUZZ_SUMMARY), 3)
        rejected = {
            "zero trials": FUZZ_SUMMARY.replace("3 trials", "0 trials"),
            "only seeded trials": FUZZ_SUMMARY.replace("3 trials", "2 trials"),
            "wrong seed inventory": FUZZ_SUMMARY.replace("2/2", "1/1"),
            "missing seed execution": FUZZ_SUMMARY.replace("2/2", "1/2"),
            "no product probes": FUZZ_SUMMARY.replace("probes=13", "probes=0"),
            "over trial budget": FUZZ_SUMMARY.replace("3 trials", "6 trials"),
            "mixed summaries": FUZZ_SUMMARY + "\n" + FUZZ_SUMMARY,
        }
        for label, summary in rejected.items():
            with self.subTest(label=label), self.assertRaises(CandidateError):
                verify(summary)
        with self.assertRaises(CandidateError):
            verify(FUZZ_SUMMARY, FUZZ_ACTIVITY.replace("protocol-request", "xlsx-roundtrip"))
        with self.assertRaises(CandidateError):
            verify(FUZZ_SUMMARY, FUZZ_ACTIVITY + "[WARNING] Could not instrument a product class\n")

    def test_pit_xml_must_show_the_release_mutation_control_was_exercised(self):
        self.assertEqual(delivery.verify_mutations_xml(self.write("mutations.xml", PASSING_MUTATIONS)), 1)
        rejected = {
            "unreadable XML": "<mutations>",
            "empty report": "<mutations/>",
            "wrong target": PASSING_MUTATIONS.replace(
                "vocabulary.RgbHex</mutatedClass>", "vocabulary.Other</mutatedClass>"
            ),
            "wrong mutator": PASSING_MUTATIONS.replace("NegateConditionalsMutator", "MathMutator"),
            "survivor": PASSING_MUTATIONS.replace('status="KILLED"', 'status="SURVIVED"'),
            "no executed tests": PASSING_MUTATIONS.replace('numberOfTestsRun="1"', 'numberOfTestsRun="0"'),
        }
        for label, xml in rejected.items():
            with self.subTest(label=label), self.assertRaises(CandidateError):
                delivery.verify_mutations_xml(self.write("mutations.xml", xml))

    def test_python_control_log_must_show_a_nonempty_unskipped_run(self):
        log = (
            "test_one (test_sample.SampleTest.test_one) ... ok\n"
            "test_two (test_sample.SampleTest.test_two) ... ok\n"
            "test_three (test_sample.SampleTest.test_three) ... ok\n"
            "----------------------------------------------------------------------\nRan 3 tests in 0.125s\n\nOK\n"
        )
        self.assertEqual(delivery.verify_control_log(self.write("control-tests.log", log)), 3)
        rejected = {
            "zero tests": log.replace("Ran 3 tests", "Ran 0 tests"),
            "skipped tests": log.replace("OK", "OK (skipped=1)"),
            "failed tests": log.replace("OK", "FAILED (failures=1)"),
            "missing test events": "Ran 3 tests in 0.125s\n\nOK\n",
        }
        for label, output in rejected.items():
            with self.subTest(label=label), self.assertRaises(CandidateError):
                delivery.verify_control_log(self.write("control-tests.log", output))

    def test_control_result_stream_excludes_test_diagnostics(self):
        class NoisyTest(unittest.TestCase):
            def test_reports_diagnostics(self):
                print("test stdout")
                print("test stderr", file=sys.stderr)

        suite = unittest.defaultTestLoader.loadTestsFromTestCase(NoisyTest)
        transcript = io.StringIO()
        diagnostics = io.StringIO()
        with (
            mock.patch.object(unittest.defaultTestLoader, "discover", return_value=suite),
            contextlib.redirect_stdout(diagnostics),
            contextlib.redirect_stderr(diagnostics),
        ):
            successful = delivery.release_control_tests(transcript)
        self.assertTrue(successful)
        self.assertEqual(diagnostics.getvalue(), "test stdout\ntest stderr\n")
        self.assertEqual(delivery.verify_control_log(self.write("control-tests.log", transcript.getvalue())), 1)

    def test_retained_run_counts_must_match_raw_evidence(self):
        evidence = self.payload / "evidence"
        evidence.mkdir()
        tests = "TEST-FixtureTest.xml"
        deterministic = evidence / "deterministic-results.tar.gz"
        names = [lane + "/" + tests for lane in delivery.DETERMINISTIC_LANES]
        self.write_reports(deterministic, names)
        for lane in ("runtime-amd64", "runtime-arm64", "devcontainer"):
            self.write_reports(evidence / (lane + "-results.tar.gz"), [tests])
        seeds = delivery.fuzz_seed_count()
        self.write(
            "evidence/active-fuzz.log",
            FUZZ_ACTIVITY
            + f"JQF completed {seeds + 1} trials; seeds executed={seeds}/{seeds}; product coverage probes=13\n"
            "\nBUILD SUCCESSFUL in 1s\n",
        )
        self.write("evidence/mutations.xml", PASSING_MUTATIONS)
        self.write(
            "evidence/control-tests.log",
            "test_control (test_sample.SampleTest.test_control) ... ok\nRan 1 test in 0.125s\n\nOK\n",
        )
        counts = {
            "deterministic": len(names),
            "active-fuzz": seeds + 1,
            "bounded-pit": 1,
            "runtime-amd64": 1,
            "runtime-arm64": 1,
            "devcontainer": 1,
        }
        checks = {"suites": [{"id": lane, "tests": count} for lane, count in counts.items()]}
        delivery.verify_retained_execution(self.payload, checks)

        self.write_reports(evidence / "runtime-amd64-results.tar.gz", [tests, "TEST-Other.xml"])
        with self.assertRaisesRegex(CandidateError, "Retained test count differs for runtime-amd64"):
            delivery.verify_retained_execution(self.payload, checks)

        self.write_reports(evidence / "runtime-amd64-results.tar.gz", [tests])
        self.write_reports(deterministic, names[:-1])
        with self.assertRaisesRegex(CandidateError, "Missing required deterministic test lanes"):
            delivery.verify_retained_execution(self.payload, checks)


if __name__ == "__main__":
    unittest.main()
