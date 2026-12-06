"""Build the portable installers from one pinned Go source module."""

import os
import re
import shutil
import subprocess

from release_tooling.portable_archive import ROOT, encoded, require
from release_tooling.portable_targets import TARGETS

MODULE = ROOT / "release/installer"
LAUNCHER = ROOT / "release/portable-posix/gridgrind"
CRT_LINK = "gridgrind/installer/internal/systemcrt.minimum"


def launcher_bytes(java):
    template = LAUNCHER.read_bytes()
    marker = b"@JAVA_PATH@"
    require(template.count(marker) == 1, "The launcher needs one Java path")
    return template.replace(marker, java.encode("ascii"))


def package_pins(target, facts):
    return (
        encoded(
            {
                "target": target,
                "version": facts["version"],
                "bytes": facts["archiveBytes"],
                "archiveSha256": facts["archiveSha256"],
                "jarSha256": facts["jarSha256"],
            }
        )
        .decode("ascii")
        .strip()
    )


def go_tool():
    go = shutil.which("go")
    require(go is not None, "Install the pinned Go toolchain to build portable packages")
    pin = re.search(r"^go ([0-9.]+)$", (MODULE / "go.mod").read_text(), re.MULTILINE).group(1)
    env = dict(
        os.environ,
        CGO_ENABLED="0",
        GOAMD64="v1",
        GOARM64="v8.0",
        GOTOOLCHAIN="local",
        GOWORK="off",
        GOENV="off",
        GOFLAGS="",
        GOEXPERIMENT="",
    )
    for key in ("GOOS", "GOARCH"):
        env.pop(key, None)
    observed = subprocess.check_output([go, "version"], env=env, text=True, timeout=30).split()
    require(observed[:3] == ["go", "version", f"go{pin}"], f"Expected Go {pin}")
    return [go], env


def compile_go(tool, system, arch, output, source, *flags):
    go, env = tool
    subprocess.run(
        [*go, "build", "-mod=readonly", "-trimpath", "-buildvcs=false", *flags, "-o", output.resolve(), source],
        cwd=MODULE,
        env={**env, "GOOS": system, "GOARCH": arch},
        check=True,
        timeout=180,
    )


def compile_installer(target, facts, output):
    cell = TARGETS[target]
    compile_go(
        go_tool(),
        cell.goos,
        cell.goarch,
        output,
        ".",
        "-ldflags",
        f"-X 'main.packagePins={package_pins(target, facts)}'",
    )
    if cell.goos == "darwin":
        # The Go internal linker hardcodes a.out as the ad-hoc signature identifier.
        subprocess.run(
            [
                "/usr/bin/codesign",
                "--force",
                "--sign",
                "-",
                "--timestamp=none",
                "--identifier",
                f"install-gridgrind-{target}",
                output.resolve(),
            ],
            check=True,
            timeout=30,
        )
