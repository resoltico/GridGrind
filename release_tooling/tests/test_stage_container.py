"""Refuse bad or missing image inputs before a builder can use them."""

import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from release_tooling import stage_container as stage
from release_tooling.release_delivery import inspect_container_sources, verify_runtime_provenance


class StagedApplicationTest(unittest.TestCase):
    def test_corresponding_sources_can_run_the_container_tooling(self):
        repository = Path(__file__).resolve().parents[2]
        with tempfile.TemporaryDirectory() as working:
            root = Path(working)
            for name in stage.CORRESPONDING_INPUTS:
                destination = root / name
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(repository / name, destination)
            for module in ("stage_container", "prepare_container_sources"):
                result = subprocess.run(
                    [sys.executable, "-E", "-B", "-m", "release_tooling." + module, "--help"],
                    cwd=root,
                    capture_output=True,
                    text=True,
                    timeout=30,
                )
                self.assertEqual(result.returncode, 0, result.stderr)
                self.assertIn("usage:", result.stdout)

    def test_retained_input_and_recipe_are_sealed_before_use(self):
        repository = Path(__file__).resolve().parents[2]
        with tempfile.TemporaryDirectory() as working:
            root = Path(working)
            jar = root / "application.jar"
            output = root / "context"
            with zipfile.ZipFile(jar, "w") as archive:
                archive.writestr(
                    "META-INF/MANIFEST.MF",
                    "Main-Class: dev.erst.gridgrind.cli.App\nImplementation-Version: test-identity\n",
                )
            sha = stage.sha_file(jar)
            with self.assertRaisesRegex(stage.CandidateError, "missing"):
                stage.stage_context(repository, root / "missing.jar", output, sha)
            with self.assertRaisesRegex(stage.CandidateError, "SHA-256"):
                stage.stage_context(repository, jar, output, "sha256:" + "0" * 64)
            self.assertFalse(output.exists())
            with self.assertRaisesRegex(stage.CandidateError, "release version"):
                stage.stage_context(repository, jar, output, sha, "other")
            self.assertEqual("test-identity", stage.stage_context(repository, jar, output, sha))
            self.assertEqual(sha, stage.sha_file(output / "gridgrind.jar"))
            self.assertFalse((output / "gradlew").exists())
            inputs = stage.input_hashes(repository, None)
            (output / "Dockerfile").write_text("changed")
            with self.assertRaisesRegex(stage.CandidateError, "input differs"):
                stage.verify_context(output, inputs, sha, "test-identity")
            (output / "Dockerfile").unlink()
            with self.assertRaisesRegex(stage.CandidateError, "missing inputs"):
                stage.verify_context(output, inputs, sha, "test-identity")

    def test_candidate_rejects_omitted_corresponding_recipe_input(self):
        manifest = {
            "version": "1.0.0",
            "sources": [],
            "gridgrindBuildSources": [
                {"sourcePath": name}
                for name in stage.CORRESPONDING_INPUTS
                if name != "release_tooling/stage_container.py"
            ],
        }
        with self.assertRaisesRegex(stage.CandidateError, "source set differs"):
            inspect_container_sources(Path("unused"), "1.0.0", manifest)

    def test_attestation_must_bind_the_staged_jar_parameter(self):
        parameters = {"GRIDGRIND_JAR_SHA256": "a" * 64}
        external = {
            "configSource": {"path": "Dockerfile"},
            "request": {"args": {"build-arg:GRIDGRIND_JAR_SHA256": "a" * 64}},
        }
        runtime = {
            "statements": {
                "linux/arm64": {
                    "https://slsa.dev/provenance/v1": {
                        "predicate": {"buildDefinition": {"externalParameters": external}}
                    }
                }
            }
        }
        verify_runtime_provenance(runtime, parameters)
        external["request"]["args"]["build-arg:GRIDGRIND_JAR_SHA256"] = "b" * 64
        with self.assertRaisesRegex(stage.CandidateError, "staged runtime recipe"):
            verify_runtime_provenance(runtime, parameters)
