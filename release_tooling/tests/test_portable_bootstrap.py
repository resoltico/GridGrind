"""Run the shipped POSIX snippets against a fixture downloader."""

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from release_tooling import portable_linux as linux
from release_tooling.portable_archive import digest
from release_tooling.portable_bootstrap import ROOT, format_bootstrap, verify_target
from release_tooling.portable_targets import asset_names

QUICK = ROOT / "release/portable-posix/quick-install.sh"
END = "# End of GridGrind bootstrap\n"


@unittest.skipIf(sys.platform == "win32", "bootstrap integration fixtures require POSIX subprocess and shell semantics")
class BootstrapTest(unittest.TestCase):
    def setUp(self):
        self.temp = Path(self.enterContext(tempfile.TemporaryDirectory())).resolve()
        self.tools = self.temp / "tools"
        self.tools.mkdir()
        self.downloads = self.temp / "downloads"
        self.downloads.mkdir()
        self.payload = self.temp / "payload"
        self.marker = self.temp / "marker"
        self.requests = self.temp / "requests"
        self.transfer_paths = self.temp / "transfer-paths"
        self.env = {
            **os.environ,
            "PATH": f"{self.tools}:/usr/bin:/bin",
            "TMPDIR": str(self.downloads),
            "MARKER": str(self.marker),
            "REQUESTS": str(self.requests),
            "TRANSFER_PATHS": str(self.transfer_paths),
            "PAYLOAD": str(self.payload),
            "HOME": str(self.downloads),
        }
        curl = self.tools / "curl"
        curl.write_text("""#!/bin/sh
if [ "$2" = --version ]; then
    echo "curl ${FIXTURE_VERSION:-8.7.1} test transport"
    exit 0
fi
while [ "$#" -gt 2 ]; do shift; done
printf '%s\\n' "$2" >> "$REQUESTS"
printf '%s\\n' "$1" >> "$TRANSFER_PATHS"
if [ -n "${ASSETS:-}" ]; then
    cp "$ASSETS/${2##*/}" "$1" || exit
else
    cp "$PAYLOAD" "$1" || exit
fi
exit "${FIXTURE_STATUS:-0}"
""")
        curl.chmod(0o755)
        uname = self.tools / "uname"
        uname.write_text("#!/bin/sh\ncase $1 in -s) echo Linux ;; -m) echo aarch64 ;; esac\n")
        uname.chmod(0o755)
        for name, body in {
            "realpath": 'printf "%s\\n" "$3"',
            "stat": 'printf "%s 700\\n" "$(id -u)"',
        }.items():
            tool = self.tools / name
            tool.write_text("#!/bin/sh\n" + body + "\n")
            tool.chmod(0o755)
        if shutil.which("sha256sum", path="/usr/bin:/bin") is None:
            sha = self.tools / "sha256sum"
            sha.write_text('#!/bin/sh\nexec /usr/bin/shasum -a 256 "$@"\n')
            sha.chmod(0o755)

    def quick(self, *args, **changes):
        return subprocess.run(
            ["/bin/sh", "-c", QUICK.read_text(), "gridgrind-bootstrap", *args],
            env={**self.env, **changes},
            capture_output=True,
            timeout=15,
        )

    def test_quick_bootstrap_requires_complete_bounded_download_and_forwards_flags(self):
        prefix = '#!/bin/sh\nprintf "%s\\n" "$@" > "$MARKER"\n'
        invalid = (
            (prefix + END, {"FIXTURE_STATUS": "18"}),
            (prefix, {}),
            ("", {}),
            ("#!/usr/bin/env sh\n" + prefix + END, {}),
            (prefix + ("#" * 1048576) + "\n" + END, {}),
            (prefix + "if\n" + END, {}),
            (prefix + END, {"FIXTURE_VERSION": "8.3.0"}),
        )
        for index, (data, env) in enumerate(invalid):
            with self.subTest(case=index):
                self.payload.write_text(data)
                self.assertNotEqual(self.quick("uninstall", **env).returncode, 0)
                self.assertFalse(self.marker.exists())
                self.assertFalse(list(self.downloads.iterdir()))
        self.payload.write_text(prefix + END)
        proc = self.quick("uninstall", "--data-dir", "/some/data path")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertEqual(self.marker.read_text(), "uninstall\n--data-dir\n/some/data path\n")
        self.assertFalse(list(self.downloads.iterdir()))
        for path in self.transfer_paths.read_text().splitlines():
            self.assertTrue(path.startswith("/tmp/gridgrind-bootstrap."))
            self.assertFalse(Path(path).exists())

    def stage_assets(self):
        assets = self.temp / "assets"
        assets.mkdir()
        verified = {}
        for target, platform in (("macos-arm64", "mac"), ("linux-x64", "linux"), ("linux-arm64", "linux")):
            package, name = asset_names("0.80.0", target)
            (assets / name).write_text(f'#!/bin/sh\n# {target}\nprintf "%s\\n" "$@" > "$MARKER"\n')
            (assets / package).write_bytes(f"verified fixture bytes for {target}".encode())
            values = {"platform": platform}
            for role, filename in [("helper", name), ("package", package)]:
                path = assets / filename
                values.update({role: filename, role + "_size": str(path.stat().st_size), role + "_sha": digest(path)})
            verified[target] = values
        return assets, verified

    def test_saved_bootstrap_pins_one_release_and_uninstall_fetches_only_helper(self):
        assets, verified = self.stage_assets()
        bootstrap = format_bootstrap("0.80.0", verified)
        self.assertNotIn("/latest/", bootstrap)
        command = ["/bin/sh", "-c", bootstrap, "install.sh", "uninstall"]
        env = {**self.env, "ASSETS": str(assets)}
        result = subprocess.run(command, env=env, capture_output=True, timeout=15)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.marker.read_text(), "uninstall\n")
        self.assertEqual(
            self.requests.read_text(),
            "https://github.com/resoltico/GridGrind/releases/download/v0.80.0/install-gridgrind-linux-arm64\n",
        )
        self.marker.unlink()
        helper = assets / "install-gridgrind-linux-arm64"
        helper.write_text(helper.read_text().replace("printf", "false "))
        failed = subprocess.run(command, env=env, capture_output=True, timeout=15)
        self.assertNotEqual(failed.returncode, 0)
        self.assertIn(b"SHA-256 differs", failed.stderr)
        self.assertFalse(self.marker.exists())
        self.assertFalse(list(self.downloads.iterdir()))

    def test_bootstrap_refuses_an_unselected_native_target_without_downloading(self):
        assets, verified = self.stage_assets()
        target = "macos-arm64"
        selected = {target: verified[target]}
        with self.assertRaisesRegex(ValueError, "Incomplete POSIX target inventory"):
            format_bootstrap("0.80.0", verified, targets=(target,))
        script = format_bootstrap("0.80.0", selected, targets=(target,))
        command = ["/bin/sh", "-c", script, "install.sh", "uninstall"]
        result = subprocess.run(command, env={**self.env, "ASSETS": str(assets)}, capture_output=True, timeout=15)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn(b"no installer", result.stderr)
        self.assertFalse(self.requests.exists())

    def test_saved_bootstrap_forwards_locations_and_refuses_invalid_arguments_before_downloading(self):
        assets, verified = self.stage_assets()
        bootstrap = format_bootstrap("0.80.0", verified)
        command = ["/bin/sh", "-c", bootstrap, "install.sh"]
        env = {**self.env, "ASSETS": str(assets)}
        for args in (
            ("--uninstall",),
            ("uninstall", "--archive", "/tmp/input archive.tar.gz"),
            ("install", "--data-dir", "/tmp/one", "--data-dir", "/tmp/two"),
        ):
            with self.subTest(args=args):
                result = subprocess.run([*command, *args], env=env, capture_output=True, timeout=15)
                self.assertEqual(result.returncode, 1, result.stderr)
                self.assertFalse(self.requests.exists())
        arguments = (
            "install",
            "--archive",
            "/tmp/input archive.tar.gz",
            "--data-dir",
            "/tmp/data dir",
            "--bin-dir",
            "/tmp/bin dir",
        )
        result = subprocess.run([*command, *arguments], env=env, capture_output=True, timeout=15)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(self.marker.read_text(), "\n".join(arguments) + "\n")
        self.assertEqual(len(self.requests.read_text().splitlines()), 1)
        self.assertFalse(list(self.downloads.iterdir()))

    def test_verifier_refuses_relabelled_archives_and_helpers(self):
        assets = self.temp / "assets"
        assets.mkdir()
        jar = self.temp / "gridgrind.jar"
        with zipfile.ZipFile(jar, "w") as archive:
            archive.writestr("META-INF/MANIFEST.MF", "Implementation-Version: 0.80.0\n")
            for name in ("LICENSE", "PROJECT-NOTICE.md", "NOTICE"):
                archive.writestr("licenses/" + name, name)
        jar_sha = digest(jar)

        def elf(target):
            machine = {"linux-x64": 62, "linux-arm64": 183}[target]
            return b"\x7fELF\x02\x01\x01" + bytes(11) + machine.to_bytes(2, "little")

        def vendor(target, directory, work):
            runtime = work / "image"
            runtime.mkdir(mode=0o755)
            (runtime / "release").write_text(target)
            return runtime, {"target": target}

        def build(target, facts, output):
            # The actual rebuild is exercised with native release inputs.
            output.write_bytes(elf(target) + facts["archiveSha256"].encode())
            return {"name": output.name, "bytes": output.stat().st_size, "sha256": digest(output)}

        receipts = {}
        self.enterContext(patch.object(linux, "vendor_inputs", vendor))
        self.enterContext(patch.object(linux, "build_installer", build))
        for target in ("linux-x64", "linux-arm64"):
            args = argparse.Namespace(
                action="build",
                target=target,
                version="0.80.0",
                jar=jar,
                jar_sha256=jar_sha,
                archive=assets / f"gridgrind-0.80.0-{target}.tar.gz",
                vendor_dir=self.temp,
            )
            work = self.temp / f"produce-{target}"
            work.mkdir()
            facts = linux.package(args, work)
            facts["installer"] = build(target, facts, assets / f"install-gridgrind-{target}")
            receipts[target] = facts
            (assets / (target + ".json")).write_text(json.dumps(facts))

        arm = "linux-arm64"
        x64 = "linux-x64"
        arm_receipt = receipts[arm]
        receipt = assets / (arm + ".json")

        def check():
            with tempfile.TemporaryDirectory(dir=self.temp) as work:
                return verify_target(assets, arm, "0.80.0", jar, jar_sha, self.temp, Path(work))

        self.assertEqual(check(), check())
        archive = assets / arm_receipt["archive"]
        original = archive.read_bytes()
        archive.write_bytes((assets / receipts[x64]["archive"]).read_bytes())
        receipt.write_text(
            json.dumps({**arm_receipt, "archiveSha256": digest(archive), "archiveBytes": archive.stat().st_size})
        )
        with self.assertRaisesRegex(ValueError, "verified inventory"):
            check()
        archive.write_bytes(original)

        helper = assets / arm_receipt["installer"]["name"]
        helper.write_bytes((assets / receipts[x64]["installer"]["name"]).read_bytes())
        altered = {
            **arm_receipt,
            "installer": {"name": helper.name, "bytes": helper.stat().st_size, "sha256": digest(helper)},
        }
        receipt.write_text(json.dumps(altered))
        with self.assertRaisesRegex(ValueError, "Wrong Linux architecture"):
            check()

        helper.write_bytes(elf(arm) + b"unpaired helper")
        altered["installer"].update(bytes=helper.stat().st_size, sha256=digest(helper))
        receipt.write_text(json.dumps(altered))
        with self.assertRaisesRegex(ValueError, "independently verified"):
            check()
