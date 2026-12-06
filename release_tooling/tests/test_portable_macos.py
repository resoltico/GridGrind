"""Confinement and lifecycle controls using synthetic archives and real macOS filesystem calls."""

import gzip
import io
import json
import os
import platform
import shutil
import signal
import stat
import subprocess
import tarfile
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

from release_tooling import portable_archive as archives
from release_tooling import portable_macos as portable


class ArchiveTest(unittest.TestCase):
    def archive(self, *nodes, format=tarfile.USTAR_FORMAT):
        data = io.BytesIO()
        with tarfile.open(fileobj=data, mode="w", format=format) as archive:
            for name, kind, mode in nodes:
                info = tarfile.TarInfo(name)
                info.type = kind
                info.mode = mode
                if kind in (tarfile.SYMTYPE, tarfile.LNKTYPE):
                    info.linkname = "image/ordinary"
                if kind == tarfile.REGTYPE:
                    info.size = 3
                archive.addfile(info, io.BytesIO(b"abc"))
        data.seek(0)
        return data

    def test_refuses_unsafe_or_normalization_alias_names_before_extracting(self):
        root = ("image", tarfile.DIRTYPE, 0o755)
        ordinary = ("image/ordinary", tarfile.REGTYPE, 0o644)
        for name in (
            "/image/escape",
            "image/../escape",
            "image/./escape",
            "image//escape",
            "image/ordinary",
            "image/ORDINARY",
            "other/escape",
            "image/missing/parent",
        ):
            with self.subTest(name=name), tempfile.TemporaryDirectory() as temp:
                directory = Path(temp)
                archive = directory / "image.tar.gz"
                archive.write_bytes(gzip.compress(self.archive(root, ordinary, (name, tarfile.REGTYPE, 0o644)).read()))
                with self.assertRaises(ValueError):
                    archives.extract(archive, directory, "image")
                self.assertEqual(list(directory.iterdir()), [archive])
        for name in ("image/café", "image/cafe\N{COMBINING ACUTE ACCENT}"):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, "extension"):
                archives.archive_members(
                    self.archive(root, (name, tarfile.REGTYPE, 0o644), format=tarfile.PAX_FORMAT), "image"
                )

    def test_refuses_links_sparse_extensions_devices_modes_and_totals(self):
        root = ("image", tarfile.DIRTYPE, 0o755)
        for kind, mode in (
            (tarfile.SYMTYPE, 0o644),
            (tarfile.LNKTYPE, 0o644),
            (tarfile.FIFOTYPE, 0o644),
            (tarfile.CHRTYPE, 0o644),
            (tarfile.GNUTYPE_SPARSE, 0o644),
            (tarfile.REGTYPE, 0o4755),
            (tarfile.DIRTYPE, 0o1755),
            (tarfile.DIRTYPE, 0o2755),
        ):
            with self.subTest(kind=kind, mode=mode), self.assertRaises(ValueError):
                archives.archive_members(self.archive(root, ("image/file", kind, mode)), "image")
        with patch.object(archives, "MAX_BYTES", 2), self.assertRaisesRegex(ValueError, "inventory limits"):
            archives.archive_members(self.archive(root, ("image/file", tarfile.REGTYPE, 0o644)), "image")
        with patch.object(archives, "MAX_MEMBERS", 1), self.assertRaisesRegex(ValueError, "inventory limits"):
            archives.archive_members(self.archive(root, ("image/file", tarfile.REGTYPE, 0o644)), "image")

    def test_vendor_directory_mode_is_normalized_and_output_mode_is_preserved(self):
        root = ("image", tarfile.DIRTYPE, 0o2755)
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            archive = directory / "vendor.tar.gz"
            archive.write_bytes(gzip.compress(self.archive(root, ("image/file", tarfile.REGTYPE, 0o444)).read()))
            with self.assertRaisesRegex(ValueError, "mode"):
                archives.extract(archive, directory, "image")
            previous = os.umask(0o077)
            try:
                image = archives.extract(archive, directory, "image", vendor=True)
            finally:
                os.umask(previous)
            self.assertEqual(stat.S_IMODE(image.stat().st_mode), 0o755)
            self.assertEqual(stat.S_IMODE((image / "file").stat().st_mode), 0o444)


@unittest.skipUnless(platform.system() == "Darwin" and platform.machine() == "arm64", "native Apple Silicon required")
class InstallerTest(unittest.TestCase):
    def setUp(self):
        self.directory = Path(self.enterContext(tempfile.TemporaryDirectory(dir="/private/tmp")))
        self.bin = self.directory / "bin µ [#]"
        self.bin.mkdir()
        self.env = {"HOME": str(self.directory), "PATH": "/nonexistent", "JAVA_HOME": "/broken-host-java"}
        self.root = self.bin / ".gridgrind-install"
        self.journal = self.bin / ".gridgrind-install-removal"
        self.lock = self.bin / ".gridgrind-install.lock"
        self.command = self.bin / "gridgrind"
        self.marker = self.directory / "checkpoint"
        self.sentinel = self.bin / "other-tool"
        self.sentinel.write_text("caller-owned")
        self.profile = self.directory / ".zshrc"
        self.profile.write_text("caller-profile")

    def tearDown(self):
        self.assertEqual(self.sentinel.read_text(), "caller-owned")
        self.assertEqual(self.profile.read_text(), "caller-profile")

    def fixture(self, version="1.0.0", identity="a", *, launcher_pause=False, smoke_output=None, manifest=True):
        stage = Path(tempfile.mkdtemp(dir=self.directory))
        image = stage / f"gridgrind-{version}"
        for relative in ("bin", "runtime/Contents/Home/bin", "lib", "legal"):
            (image / relative).mkdir(parents=True)
        launcher = (portable.PORTABLE / "gridgrind").read_text()
        if launcher_pause:
            anchor = 'exec "$home/runtime/Contents/Home/bin/java"'
            launcher = launcher.replace(
                anchor,
                'if [ "${PAUSE_LAUNCHER:-}" ]; then\n'
                '    printf "%s" "$home" > "$PAUSE_LAUNCHER"\n'
                "    kill -STOP $$\nfi\n" + anchor,
            )
        (image / "bin/gridgrind").write_text(launcher)
        (image / "legal/notice").write_text("Read-only vendor notice")
        (image / "lib/gridgrind.jar").write_text(f"synthetic {version} {identity}")
        jar_sha = archives.digest(image / "lib/gridgrind.jar")
        if smoke_output is None:
            smoke_output = json.dumps(
                {
                    "protocolVersion": 1,
                    "version": version,
                    "description": "fixture",
                    "documentRef": "fixture",
                    "containerImageRef": "fixture",
                },
                separators=(",", ":"),
            )
        java = image / "runtime/Contents/Home/bin/java"
        java.write_text(f"""#!/bin/sh
if [ "$3" = version ]; then
    /bin/cat <<'VERSION'
{smoke_output}
VERSION
    exit 0
fi
/bin/cat "$2"
printf '%s\\n' "$4"
""")
        for path in (image, *image.rglob("*")):
            path.chmod(0o755 if path.is_dir() or path.name in ("gridgrind", "java") else 0o644)
        (image / "legal/notice").chmod(0o444)
        record = {
            "schema": portable.SCHEMA,
            "version": version,
            "entries": archives.inventory(image),
            "jarSha256": jar_sha,
        }
        manifest_path = image / "manifest"
        if manifest:
            manifest_path.write_bytes(archives.encoded(record))
            manifest_path.chmod(0o644)
        archive = stage / f"{image.name}-macos-arm64.tar.gz"
        archives.make_archive(image, archive)
        facts = {
            "schema": portable.SCHEMA,
            "version": version,
            "archiveBytes": archive.stat().st_size,
            "archiveSha256": archives.digest(archive),
            "jarSha256": jar_sha,
            "manifestSha256": archives.digest(manifest_path) if manifest else "0" * 64,
        }
        script = stage / portable.INSTALLER
        script.write_bytes(portable.script_bytes(facts))
        script.chmod(0o755)
        return script, archive

    def installer(self, script, *args, status=0, message=None, use_default=False):
        arguments = ["/bin/sh", script, *args]
        if not use_default:
            arguments.extend(("--install-dir", self.bin))
        result = subprocess.run(
            arguments, env=self.env, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=30
        )
        self.assertEqual(result.returncode, status, result)
        if message:
            self.assertIn(message, result.stderr)
        return result

    def instrument(self, script, before):
        template = script.read_text()
        self.assertEqual(template.count(before), 1)
        # The fault injector and its private scratch are confined to this synthetic installer.
        template = template.replace("private_scratch('/private/tmp')", f"private_scratch('{self.directory}')")
        template = template.replace(
            before,
            f"""    if ($ENV{{PORTABLE_TEST_CHECKPOINT}}) {{
        open my $marker, '>', $ENV{{PORTABLE_TEST_CHECKPOINT}} or die $!;
        close $marker or die $!;
        kill 'STOP', $$;
    }}
{before}""",
        )
        injected = script.parent / "checkpoint.sh"
        injected.write_text(template)
        injected.chmod(0o755)
        return injected

    def paused(self, args, variable="PORTABLE_TEST_CHECKPOINT"):
        self.marker.unlink(missing_ok=True)
        process = subprocess.Popen(
            args,
            env={**self.env, variable: str(self.marker)},
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        self.addCleanup(self.reap, process)
        deadline = time.monotonic() + 15
        while not self.marker.exists() and process.poll() is None and time.monotonic() < deadline:
            time.sleep(0.01)
        if not self.marker.exists() and process.poll() is not None:
            self.fail(process.communicate())
        self.assertTrue(self.marker.exists(), "checkpoint did not become ready")
        pid, status = os.waitpid(process.pid, os.WUNTRACED)
        self.assertEqual(pid, process.pid)
        self.assertTrue(os.WIFSTOPPED(status))
        return process

    @staticmethod
    def reap(process):
        if process.poll() is None:
            process.kill()
        process.communicate(timeout=10)

    def held(self, script, archive):
        args = ["--archive", archive] if archive else ["--uninstall"]
        return self.paused([script, *args, "--install-dir", self.bin])

    def interrupt(self, process, termination):
        process.send_signal(termination)
        if termination == signal.SIGTERM:
            process.send_signal(signal.SIGCONT)
        process.communicate(timeout=10)
        self.assertEqual(process.returncode, 1 if termination == signal.SIGTERM else -termination)
        self.assertEqual(self.lock.is_dir(), termination == signal.SIGKILL)

    def test_qa_bsd_primitive_and_umask_hazards(self):
        occupied = self.directory / "occupied"
        occupied.mkdir()
        subprocess.run(["/bin/ln", "-sh", "synthetic-target", occupied], check=True)
        self.assertEqual(os.readlink(occupied / "synthetic-target"), "synthetic-target")
        foreign = self.directory / "foreign"
        foreign.symlink_to(occupied)
        next_link = self.directory / "next"
        next_link.symlink_to("synthetic-next")
        subprocess.run(["/bin/mv", "-hf", next_link, foreign], check=True)
        self.assertEqual(os.readlink(foreign), "synthetic-next")
        _, archive = self.fixture()
        old = os.umask(0o077)
        try:
            subprocess.run(["/usr/bin/tar", "-xf", archive, "-C", occupied], check=True)
        finally:
            os.umask(old)
        self.assertEqual(stat.S_IMODE((occupied / "gridgrind-1.0.0/bin/gridgrind").stat().st_mode), 0o700)

    def test_usage_default_install_reinstall_and_offline_uninstall(self):
        script, archive = self.fixture()
        saved = self.directory / "saved-installer.sh"
        saved.write_bytes(script.read_bytes())
        saved.chmod(0o644)
        self.assertEqual(archives.digest(saved), archives.digest(script))
        with self.assertRaises(PermissionError):
            subprocess.run([saved, "--help"], env=self.env, check=True, timeout=10)
        script = saved
        self.assertIn(
            "/bin/sh ./install-gridgrind-macos-arm64.sh", self.installer(script, "--help", use_default=True).stdout
        )
        self.installer(script, status=2, use_default=True)
        self.installer(script, "--archive", archive, "--uninstall", status=2)
        default = self.directory / ".local/bin"
        self.installer(script, "--uninstall", use_default=True)
        self.assertFalse(default.parent.exists())
        self.installer(script, "--archive", self.sentinel, status=1, use_default=True, message="archive length")
        self.assertFalse(default.parent.exists())
        self.installer(script, "--archive", archive, use_default=True)
        self.assertEqual(stat.S_IMODE(default.stat().st_mode), 0o700)
        self.installer(script, "--archive", archive)
        selector = self.command.lstat().st_ino
        target = self.command.resolve()
        launched = subprocess.run(
            [self.command, "version", "--format", "structured"],
            cwd=self.directory,
            env=self.env,
            capture_output=True,
            check=True,
            timeout=10,
        )
        self.assertEqual(json.loads(launched.stdout)["version"], "1.0.0")
        self.assertFalse(launched.stderr)
        self.installer(script, "--archive", archive)
        self.assertEqual(self.command.lstat().st_ino, selector)
        self.assertEqual(self.command.resolve(), target)
        self.assertEqual(stat.S_IMODE(target.stat().st_mode), 0o755)
        archive.unlink()
        self.installer(script, "--uninstall")
        self.installer(script, "--uninstall")
        self.assertFalse(self.root.exists())
        self.assertTrue((default / "gridgrind").is_symlink())
        self.installer(script, "--uninstall", use_default=True)

    def test_default_creation_refuses_linked_or_writable_parent(self):
        script, archive = self.fixture()
        local = self.directory / ".local"
        local.symlink_to(self.bin)
        self.installer(script, "--archive", archive, status=1, use_default=True, message="linked")
        self.assertFalse((self.bin / "bin").exists())
        local.unlink()
        local.mkdir()
        local.chmod(0o1777)
        self.installer(script, "--archive", archive, status=1, use_default=True, message="safe namespace")
        self.assertFalse((local / "bin").exists())

    def test_upgrade_twice_paused_launcher_downgrade_and_version_conflicts(self):
        a, archive_a = self.fixture(launcher_pause=True)
        alternate, archive_alternate = self.fixture(identity="different")
        b, archive_b = self.fixture("1.0.1")
        c, archive_c = self.fixture("1.0.2")
        self.installer(a, "--archive", archive_a)
        self.installer(alternate, "--archive", archive_alternate, status=1, message="Different bytes")
        argument = "literal ; $() [µ] *"
        paused = self.paused([self.command, "check", argument], variable="PAUSE_LAUNCHER")
        original = Path(self.marker.read_text())
        self.installer(b, "--archive", archive_b)
        self.installer(c, "--archive", archive_c)
        self.installer(alternate, "--archive", archive_alternate, status=1, message="Different bytes")
        paused.send_signal(signal.SIGCONT)
        output, error = paused.communicate(timeout=10)
        self.assertEqual((paused.returncode, output, error), (0, f"synthetic 1.0.0 a{argument}\n", ""))
        self.assertTrue(original.is_dir())
        self.assertEqual(len(list((self.root / "generations").iterdir())), 3)
        self.installer(a, "--archive", archive_a)
        self.assertEqual(self.command.resolve(), original / "bin/gridgrind")
        self.installer(b, "--uninstall")
        self.assertFalse(self.root.exists())

    def test_foreign_command_types_are_never_adopted_or_changed(self):
        script, archive = self.fixture()
        target = self.directory / "foreign-dir"
        target.mkdir()
        for kind in ("file", "dir", "fifo", "dangling", "directory-link"):
            with self.subTest(kind=kind):
                if kind == "file":
                    self.command.write_bytes(b"foreign")
                elif kind == "dir":
                    self.command.mkdir()
                elif kind == "fifo":
                    os.mkfifo(self.command)
                else:
                    self.command.symlink_to(target if kind == "directory-link" else "missing")
                info = self.command.lstat()
                self.installer(script, "--archive", archive, status=1, message="occupied")
                self.installer(script, "--uninstall", status=1, message="occupied")
                self.assertEqual(self.command.lstat().st_ino, info.st_ino)
                self.assertFalse(self.root.exists())
                self.assertEqual(list(target.iterdir()), [])
                if kind == "dir":
                    self.assertEqual(list(self.command.iterdir()), [])
                    self.command.rmdir()
                else:
                    if kind == "file":
                        self.assertEqual(self.command.read_bytes(), b"foreign")
                    self.command.unlink()

    def test_exact_ownership_refuses_modified_hardlinked_and_unknown_nodes(self):
        script, archive = self.fixture()
        self.installer(script, "--archive", archive)
        generation = self.command.resolve().parents[1]
        for relative in ("lib/gridgrind.jar", "bin/gridgrind", "manifest", "receipt"):
            path = generation / relative
            original = path.read_bytes()
            path.write_bytes(original + b"altered")
            self.installer(script, "--uninstall", status=1)
            self.assertTrue(self.command.is_symlink())
            self.assertEqual(path.read_bytes(), original + b"altered")
            path.write_bytes(original)
        jar = generation / "lib/gridgrind.jar"
        caller = self.directory / "caller-jar"
        shutil.copy2(jar, caller)
        jar.unlink()
        os.link(caller, jar)
        self.assertEqual(archives.digest(jar), archives.digest(caller))
        self.installer(script, "--uninstall", status=1, message="identity")
        self.assertEqual(caller.stat().st_nlink, 2)
        with caller.open("ab") as stream:
            stream.write(b"changed via other name")
        self.assertTrue(jar.read_bytes().endswith(b"changed via other name"))
        jar.unlink()
        jar.write_text("synthetic 1.0.0 a")
        jar.chmod(0o644)
        unknown = self.root / "foreign"
        unknown.write_text("untouched")
        self.installer(script, "--uninstall", status=1, message="Unexpected")
        self.assertEqual(unknown.read_text(), "untouched")
        unknown.unlink()
        self.installer(script, "--uninstall")

    def test_refuses_linked_state_copied_receipts_and_unsafe_directories(self):
        script, archive = self.fixture()
        self.bin.chmod(0o777)
        self.installer(script, "--archive", archive, status=1, message="writable only")
        self.bin.chmod(0o755)
        subprocess.run(["/bin/chmod", "+a", "everyone allow add_file", self.bin], check=True)
        self.installer(script, "--archive", archive, status=1, message="access control")
        subprocess.run(["/bin/chmod", "-N", self.bin], check=True)
        self.installer(script, "--archive", archive)
        second = self.directory / "second"
        second.mkdir()
        shutil.copytree(self.root, second / self.root.name)
        self.installer(
            script, "--uninstall", "--install-dir", second, status=1, use_default=True, message="ownership differs"
        )
        alias = self.directory / "alias"
        alias.symlink_to(self.bin)
        self.installer(script, "--uninstall", "--install-dir", alias, status=1, use_default=True, message="linked")
        self.installer(
            script,
            "--uninstall",
            "--install-dir",
            str(self.bin) + "\n",
            status=1,
            use_default=True,
            message="Invalid installation directory path",
        )
        generation = self.command.resolve().parents[1]
        old = generation.with_name("saved")
        generation.rename(old)
        generation.symlink_to(old)
        self.installer(script, "--uninstall", status=1)
        self.assertTrue(generation.is_symlink())
        self.assertTrue(old.is_dir())

    def observe_first_mutation(self, script):
        seen = self.directory / "first-mutation"
        observed = script.parent / "observed.sh"
        body = script.read_text()
        for anchor in ("    my $stage = private_scratch('/private/tmp');", '        mkdir "$bin/$lock", 0700'):
            self.assertEqual(body.count(anchor), 1)
            body = body.replace(anchor, f"    open my $seen, '>', '{seen}' or die $!;\n    close $seen;\n" + anchor)
        observed.write_text(body)
        return observed, seen

    def test_refuses_private_destination_before_mutation_and_preserves_outer_update(self):
        script, archive = self.fixture()
        newer, newer_archive = self.fixture("1.0.1")
        self.installer(script, "--archive", archive)
        before = archives.inventory(self.root)
        selector = (self.command.lstat().st_ino, self.command.readlink())
        payload = self.command.resolve().parents[1] / "lib"
        alias = self.directory / "payload-alias"
        alias.symlink_to(payload)
        observed, seen = self.observe_first_mutation(script)
        paths = {payload: "reserved GridGrind directory", alias: "linked"}
        mixed_case = self.bin / ".GRIDGRIND-INSTALL" / payload.relative_to(self.root)
        paths[mixed_case] = "reserved GridGrind directory"
        case_folded = self.bin / ".gridgrind-inſtall" / payload.relative_to(self.root)
        paths[case_folded] = "reserved GridGrind directory"
        for component in (
            ".gridgrind-install-removal",
            ".gridgrind-install.lock",
            ".GridGrind-Stage-synthetic",
            ".gridgrind-ſtage-unicode",
        ):
            state = self.directory / component
            state.mkdir()
            paths[state] = "reserved GridGrind directory"
        for destination, reason in paths.items():
            with self.subTest(destination=destination):
                for mode in (("--archive", archive), ("--uninstall",)):
                    self.installer(
                        observed, *mode, "--install-dir", destination, status=1, use_default=True, message=reason
                    )
                    self.assertFalse(seen.exists())
                    self.assertEqual(archives.inventory(self.root), before)
                    self.assertEqual((self.command.lstat().st_ino, self.command.readlink()), selector)
        self.installer(newer, "--archive", newer_archive)
        self.assertNotEqual(self.command.readlink(), selector[1])
        self.assertTrue(payload.is_dir())
        self.installer(script, "--uninstall")
        self.assertFalse(self.root.exists())

    def test_refuses_unsafe_ancestors_before_staging_or_locking(self):
        script, archive = self.fixture()
        self.directory.chmod(0o755)
        self.addCleanup(self.directory.chmod, 0o700)
        shared = self.directory / "shared"
        shared.mkdir()
        leaf = shared / "private-looking-bin"
        leaf.mkdir(mode=0o700)
        neighbor = leaf / "neighbor"
        neighbor.write_text("caller-owned")
        observed, seen = self.observe_first_mutation(script)
        for kind in ("mode", "acl", "sticky-acl"):
            with self.subTest(kind=kind):
                shared.chmod({"mode": 0o777, "acl": 0o755, "sticky-acl": 0o1777}[kind])
                if kind != "mode":
                    subprocess.run(
                        ["/bin/chmod", "+a", "everyone allow delete_child,add_subdirectory", shared], check=True
                    )
                    subprocess.run(["/usr/bin/xattr", "-w", "com.gridgrind.fixture", "synthetic", shared], check=True)
                try:
                    for mode in (("--archive", archive), ("--uninstall",)):
                        self.installer(
                            observed,
                            *mode,
                            "--install-dir",
                            leaf,
                            status=1,
                            use_default=True,
                            message="unsafe namespace" if kind == "mode" else "unsupported access control",
                        )
                        self.assertFalse(seen.exists())
                        self.assertEqual(list(leaf.iterdir()), [neighbor])
                        self.assertEqual(neighbor.read_text(), "caller-owned")
                finally:
                    if kind != "mode":
                        subprocess.run(["/bin/chmod", "-N", shared], check=True)
        # Allow a trusted sticky parent, with a deny-only ACL on a separate ancestor.
        shared.chmod(0o1777)
        subprocess.run(["/bin/chmod", "+a", "everyone deny delete", shared], check=True)
        try:
            self.installer(script, "--archive", archive, "--install-dir", leaf, use_default=True)
            self.installer(script, "--uninstall", "--install-dir", leaf, use_default=True)
            self.assertEqual(list(leaf.iterdir()), [neighbor])
        finally:
            subprocess.run(["/bin/chmod", "-N", shared], check=True)

    def test_namespace_rechecks_refuse_activation_removal_and_cleanup(self):
        script, archive = self.fixture()
        for installing, anchor in (
            (True, "    check_bin();\n    verify_selector($old, !defined($old));"),
            (False, "    check_bin();\n    verify_selector($target, 1);"),
        ):
            with self.subTest(installing=installing):
                if not installing:
                    self.installer(script, "--archive", archive)
                old_selector = self.command.readlink() if self.command.is_symlink() else None
                paused = self.held(self.instrument(script, anchor), archive if installing else None)
                self.directory.chmod(0o777)
                try:
                    paused.send_signal(signal.SIGCONT)
                    _, error = paused.communicate(timeout=20)
                    self.assertEqual(paused.returncode, 1, error)
                    self.assertIn("unsafe namespace", error)
                    self.assertIn("Could not release installer lock", error)
                    self.assertTrue(self.lock.is_dir())
                    self.assertEqual(self.command.readlink() if self.command.is_symlink() else None, old_selector)
                finally:
                    self.directory.chmod(0o700)
                self.assertEqual(self.journal.exists(), not installing)
                self.lock.rmdir()
                self.installer(script, "--uninstall")

    def test_bounded_input_refusal_and_private_copy(self):
        script, archive = self.fixture()
        observed = script.parent / "observed.sh"
        marker = self.directory / "extraction-visited"
        body = script.read_text().replace(
            "    my ($archive, $directory, $device) = @_;",
            f"    open my $seen, '>', '{marker}' or die $!;\n"
            "    close $seen or die $!;\n"
            "    my ($archive, $directory, $device) = @_;",
        )
        observed.write_text(body)
        observed.chmod(0o755)
        pathname = self.directory / "archive"
        os.mkfifo(pathname)
        for kind in ("fifo", "symlink", "directory", "oversized", "same-size-tamper"):
            if kind == "symlink":
                pathname.symlink_to(archive)
            if kind == "directory":
                pathname.mkdir()
            if kind == "oversized":
                pathname.write_bytes(archive.read_bytes() + b"x")
            if kind == "same-size-tamper":
                pathname.write_bytes(b"x" * archive.stat().st_size)
            self.installer(observed, "--archive", pathname, status=1, message="archive")
            self.assertFalse(marker.exists())
            (pathname.rmdir if kind == "directory" else pathname.unlink)()
            self.assertFalse(self.lock.exists())
            self.assertFalse(self.root.exists())
        original = archive.read_bytes()
        grow = self.instrument(observed, "    my $left = $pins->{archiveBytes} + 1;")
        process = self.held(grow, archive)
        with archive.open("ab") as stream:
            stream.write(b"growing" * 10000)
        process.send_signal(signal.SIGCONT)
        _, error = process.communicate(timeout=10)
        self.assertEqual(process.returncode, 1, error)
        self.assertIn("private archive copy differs", error)
        self.assertFalse(marker.exists())
        self.assertFalse(self.root.exists())
        archive.write_bytes(original)
        copied = self.instrument(
            script, "    my $verified_image = extract_and_verify($copy, $expanded, $stage_device);"
        )
        process = self.held(copied, archive)
        archive.write_bytes(b"replaced after copying")
        process.send_signal(signal.SIGCONT)
        _, error = process.communicate(timeout=10)
        self.assertEqual(process.returncode, 0, error)
        self.assertTrue(self.command.is_symlink())

    def test_missing_manifest_wrong_version_and_extra_frames_fail_before_commit(self):
        for kwargs in (
            {"manifest": False},
            {"smoke_output": '{"version":"1.0.0","error":"lookalike"}'},
            {
                "smoke_output": '{"protocolVersion":1,"version":"2.0.0","description":"fixture",'
                '"documentRef":"fixture","containerImageRef":"fixture"}'
            },
            {
                "smoke_output": '{"protocolVersion":1,"version":"1.0.0","description":"fixture",'
                '"documentRef":"fixture","containerImageRef":"fixture"}\n{}'
            },
        ):
            with self.subTest(kwargs=kwargs):
                script, archive = self.fixture(**kwargs)
                self.installer(script, "--archive", archive, status=1)
                self.assertFalse(self.root.exists())
                self.assertFalse(self.lock.exists())

    def test_interrupted_first_install_and_inactive_generation_removal(self):
        script, archive = self.fixture()
        for anchor, published in [
            ('            publish_absent($new_root, "$bin/$root");', False),
            ('    my $next = "$construction/selector";', True),
            ("    verify_selector($target, 0);\n    check_image", True),
        ]:
            for termination in (signal.SIGTERM, signal.SIGKILL):
                with self.subTest(anchor=anchor, signal=termination):
                    injected = self.instrument(script, anchor)
                    process = self.held(injected, archive)
                    self.interrupt(process, termination)
                    self.assertEqual(self.root.is_dir(), published)
                    self.assertEqual(self.command.is_symlink(), "check_image" in anchor)
                    if termination == signal.SIGKILL:
                        self.installer(script, "--uninstall", status=1, message=str(self.lock))
                        self.lock.rmdir()
                    self.installer(script, "--uninstall")
                    self.assertFalse(self.root.exists())

    def test_upgrade_publication_interruption_and_lock_contention(self):
        script, archive = self.fixture()
        newer, newer_archive = self.fixture("1.0.1")
        for anchor, published, switched in [
            ('            publish_absent($image, "$bin/$relative");', False, False),
            ('    my $next = "$construction/selector";', True, False),
            ("    verify_selector($target, 0);\n    check_image", True, True),
        ]:
            for termination in (signal.SIGTERM, signal.SIGKILL):
                with self.subTest(anchor=anchor, signal=termination):
                    self.installer(script, "--archive", archive)
                    old = os.readlink(self.command)
                    injected = self.instrument(newer, anchor)
                    process = self.held(injected, newer_archive)
                    lock_identity = self.lock.stat().st_ino
                    self.installer(script, "--archive", archive, status=1, message=str(self.lock))
                    self.installer(script, "--uninstall", status=1, message=str(self.lock))
                    self.assertEqual(self.lock.stat().st_ino, lock_identity)
                    self.interrupt(process, termination)
                    self.assertEqual(os.readlink(self.command) != old, switched)
                    self.assertTrue(self.command.resolve().is_file())
                    self.assertEqual(len(list((self.root / "generations").iterdir())), 1 + published)
                    if termination == signal.SIGKILL:
                        self.lock.rmdir()
                    self.installer(newer, "--archive", newer_archive)
                    self.installer(script, "--uninstall")

    def test_commit_refuses_newly_occupied_root_and_public_selector(self):
        script, archive = self.fixture()
        for anchor, destination in [
            ('            publish_absent($new_root, "$bin/$root");', self.root),
            ("    verify_selector($old, !defined($old));", self.command),
        ]:
            with self.subTest(destination=destination):
                injected = self.instrument(script, anchor)
                process = self.held(injected, archive)
                destination.mkdir()
                foreign = destination / "unrelated"
                foreign.write_text("caller-owned")
                process.send_signal(signal.SIGCONT)
                _, error = process.communicate(timeout=10)
                self.assertEqual(process.returncode, 1, error)
                self.assertIn("occupied", error)
                self.assertEqual(list(destination.iterdir()), [foreign])
                self.assertEqual(foreign.read_text(), "caller-owned")
                foreign.unlink()
                destination.rmdir()
                self.installer(script, "--uninstall")

    def test_journal_recovery_at_removal_boundaries(self):
        a, archive = self.fixture()
        b, _ = self.fixture("1.0.1")
        boundaries = [
            ('        publish_absent("$stage/removal", $journal_path);', False),
            ("    my ($record, $journal_digest) = read_record", True),
            ("    for my $path (reverse sort keys %present) {", True),
            ('            rmdir "$bin/$path"', True),
            ("    unlink $journal_path or fail", True),
            ('            print "GridGrind is absent from $bin.', False),
        ]
        for anchor, journal_survives in boundaries:
            with self.subTest(anchor=anchor):
                self.installer(a, "--archive", archive)
                injected = self.instrument(a, anchor)
                process = self.held(injected, None)
                self.interrupt(process, signal.SIGKILL)
                self.assertEqual(self.journal.is_file(), journal_survives)
                self.lock.rmdir()
                if self.journal.exists():
                    self.installer(a, "--archive", archive, status=1, message="removal journal")
                self.installer(b, "--uninstall")
                self.assertFalse(self.root.exists())
                self.assertFalse(self.command.is_symlink())
                self.assertFalse(self.journal.exists())

    def test_journal_recovery_refuses_foreign_insertion_and_changed_owned_file(self):
        script, archive = self.fixture()
        self.installer(script, "--archive", archive)
        jar = self.command.resolve().parents[1] / "lib/gridgrind.jar"
        original = jar.read_bytes()
        injected = self.instrument(script, "    for my $path (reverse sort keys %present) {")
        process = self.held(injected, None)
        self.interrupt(process, signal.SIGKILL)
        self.lock.rmdir()
        unknown = self.root / "new-foreign-file"
        unknown.write_text("untouched")
        self.installer(script, "--uninstall", status=1, message="unexpected")
        self.assertEqual(unknown.read_text(), "untouched")
        unknown.unlink()
        self.command.write_text("foreign replacement")
        self.installer(script, "--uninstall", status=1, message="occupied or changed")
        self.assertEqual(self.command.read_text(), "foreign replacement")
        self.command.unlink()
        jar.write_bytes(b"changed")
        self.installer(script, "--uninstall", status=1, message="inventory differs")
        self.assertEqual(jar.read_bytes(), b"changed")
        jar.write_bytes(original)
        self.installer(script, "--uninstall")


def load_tests(loader, _tests, _pattern):
    # The release workflow executes the native installer lane separately on Apple Silicon.
    suite = loader.loadTestsFromTestCase(ArchiveTest)
    if platform.system() == "Darwin" and platform.machine() == "arm64":
        suite.addTests(loader.loadTestsFromTestCase(InstallerTest))
    return suite
