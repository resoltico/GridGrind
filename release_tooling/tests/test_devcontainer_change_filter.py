"""Check the contributor-container detector with real commit ranges."""

import os
import subprocess
import tempfile
import unittest
from pathlib import Path

DETECTOR = Path(__file__).resolve().parents[2] / ".github/checks/devcontainer-changes.sh"


@unittest.skipIf(os.name == "nt", "The contributor-container filter runs in POSIX Bash.")
class DevcontainerChangeFilterTest(unittest.TestCase):
    def setUp(self):
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.checkout = Path(scratch.name)
        self.environment = {name: value for name, value in os.environ.items() if not name.startswith("GIT_")}
        self.environment.update(GIT_CONFIG_NOSYSTEM="1", GIT_CONFIG_GLOBAL=os.devnull)
        self.git("init", "--quiet")
        self.git("config", "user.name", "GridGrind fixture")
        self.git("config", "user.email", "fixture@example.invalid")
        self.git("commit", "--quiet", "--allow-empty", "-m", "Fixture base")

    def git(self, *args):
        return subprocess.check_output(
            ["git", "-c", f"core.hooksPath={os.devnull}", *args], cwd=self.checkout, env=self.environment, text=True
        ).strip()

    def detect(self, base, head):
        return subprocess.run(
            ["bash", str(DETECTOR), base, head], cwd=self.checkout, env=self.environment, text=True, capture_output=True
        )

    def test_selects_container_inputs_and_skips_unrelated_changes(self):
        paths = {
            "cli/src/test/java/dev/erst/gridgrind/cli/golden/GoldenLauncher.java": True,
            "cli/src/test/java/dev/erst/gridgrind/cli/golden/GoldenSnapshots.java": True,
            ".devcontainer/devcontainer-lock.json": True,
            "cli/gradle.lockfile": True,
            "docs/QUICK_START.md": False,
        }
        for name, selected in paths.items():
            with self.subTest(path=name):
                base = self.git("rev-parse", "HEAD")
                file = self.checkout / name
                file.parent.mkdir(parents=True, exist_ok=True)
                file.write_text("fixture\n")
                self.git("add", "--", name)
                self.git("commit", "--quiet", "-m", "Change a single path")
                result = self.detect(base, "HEAD")
                self.assertEqual(result.returncode, 0, result.stderr)
                self.assertEqual(result.stdout.strip(), f"changed={str(selected).lower()}")

    def test_runs_without_a_base_and_refuses_an_invalid_range(self):
        for base in ("", "0" * 40):
            result = self.detect(base, "HEAD")
            self.assertEqual((result.returncode, result.stdout.strip()), (0, "changed=true"))
        result = self.detect("nonexistent-fixture-ref", "HEAD")
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(result.stdout, "")
