"""Exercise the acquisition and installation boundary in the actual container recipe."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

DOCKERFILE = Path(__file__).resolve().parents[2] / "Dockerfile"
APT_FIXTURE = """
import json
import os
from pathlib import Path
import sys

args = sys.argv[1:]
log = Path(os.environ['APT_LOG'])
calls = log.read_text().splitlines() if log.exists() else []
with log.open('a') as trace:
    trace.write(json.dumps(args) + '\\n')
scenario = os.environ['APT_SCENARIO']
if 'update' in args:
    sys.exit(0 if calls else 100)
archives = Path(next(arg.split('=', 1)[1] for arg in args if arg.startswith('Dir::Cache::archives=')))
first = archives / 'first.deb'
second = archives / 'second.deb'
if '--download-only' in args:
    if not calls:
        assert not list(archives.iterdir())
        first.write_text('authenticated archive acquired before the failure')
        sys.exit(100)
    assert first.is_file()
    if scenario == 'missing':
        sys.exit(100)
    second.write_text('authenticated archive acquired on the second attempt')
    sys.exit(0)
assert '--no-download' in args and first.is_file() and second.is_file()
sys.exit(100 if scenario == 'install-error' else 0)
"""


@unittest.skipIf(sys.platform == "win32", "APT integration fixtures require Linux shell and process semantics")
class SnapshotAptTest(unittest.TestCase):
    """Use scripted acquisition failures without fetching or installing host packages."""

    def run_helper(self, scenario, *arguments):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory).resolve()
            shell = DOCKERFILE.read_text().split("<<'SNAPSHOT_APT' /snapshot-build/apt-snapshot\n", 1)[1]
            helper = root / "apt-snapshot"
            helper.write_text(shell.split("\nSNAPSHOT_APT\n", 1)[0] + "\n")
            for name, body in {
                "sleep": "#!/bin/sh\nexit 0\n",
                "timeout": '#!/bin/sh\nshift 2\nexec "$@"\n',
                "apt-get": f"#!{sys.executable}\n{APT_FIXTURE}",
            }.items():
                stub = root / name
                stub.write_text(body)
                stub.chmod(0o755)
            log = root / "calls.jsonl"
            result = subprocess.run(
                ["/bin/sh", str(helper), *arguments],
                capture_output=True,
                text=True,
                timeout=10,
                env={
                    **os.environ,
                    "PATH": f"{root}{os.pathsep}{os.environ['PATH']}",
                    "TMPDIR": str(root),
                    "APT_LOG": str(log),
                    "APT_SCENARIO": scenario,
                },
            )
            calls = [json.loads(line) for line in log.read_text().splitlines()]
            self.assertFalse(any(path.is_dir() for path in root.iterdir()))
            return result, calls

    def test_strict_index_update_retries(self):
        result, calls = self.run_helper("update", "update")
        self.assertEqual(0, result.returncode, result.stderr)
        self.assertEqual(2, len(calls))
        self.assertEqual(calls[0], calls[1])
        self.assertEqual(["--error-on=any", "update"], calls[0][-2:])

    def test_package_retry_reuses_archives_and_installs_once(self):
        for operation in ("install", "upgrade"):
            with self.subTest(operation=operation):
                result, calls = self.run_helper("recover", operation, "-y")
                self.assertEqual(0, result.returncode, result.stderr)
                self.assertEqual(3, len(calls))
                self.assertEqual(calls[0], calls[1])
                self.assertEqual(["--download-only", operation, "-y"], calls[0][-3:])
                self.assertEqual(["--no-download", operation, "-y"], calls[2][-3:])
                self.assertEqual(calls[0][-4], calls[2][-4])

    def test_exhausted_acquisition_does_not_install(self):
        result, calls = self.run_helper("missing", "install", "-y")
        self.assertEqual(100, result.returncode, result.stderr)
        self.assertEqual(3, len(calls))
        self.assertTrue(all("--download-only" in call for call in calls))

    def test_install_failure_is_not_replayed(self):
        result, calls = self.run_helper("install-error", "install", "-y")
        self.assertEqual(100, result.returncode, result.stderr)
        self.assertEqual(1, sum("--no-download" in call for call in calls))
