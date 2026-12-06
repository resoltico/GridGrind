"""Verify Linux lifecycle observations for the downloaded native role."""

from release_tooling.release_candidate import canonical, digest, exact, read_json, require, sha_file

FOLDER = "evidence/linux-lifecycle"
RECORD = "linux-lifecycle-rehearsal.json"
STEPS = ("install", "launch-and-streams", "identical-generation", "legacy-layout-refusal", "offline-uninstall")
PREFIX = b"GridGrind native lifecycle verified: "
LOG_LIMIT = 1024 * 1024


def verify_linux_lifecycle(payload, proof, retained):
    folder = payload / FOLDER
    observed = read_json(folder / RECORD, 16 * 1024)
    exact(
        observed,
        (
            "identity",
            "target",
            "archive",
            "installer",
            "host",
            "jar",
            "linuxStage",
            "linuxManifestSha256",
            "libc",
            "image",
            "network",
            "exit",
            "stdoutSha256",
            "stderrSha256",
        ),
    )
    for field in ("identity", "target", "archive", "installer", "host"):
        require(canonical(observed[field]) == canonical(proof[field]), f"Linux lifecycle differs in {field}")
    for field in ("jar", "linuxStage", "linuxManifestSha256"):
        require(canonical(observed[field]) == canonical(retained[field]), f"Linux lifecycle differs in {field}")
    require(
        observed["network"] == "none"
        and type(observed["exit"]) is int
        and observed["exit"] == 0
        and isinstance(observed["libc"], str)
        and observed["libc"].startswith("glibc "),
        "Linux lifecycle did not pass under the qualified offline runtime conditions",
    )
    digest(observed["image"])
    for name in ("stdout", "stderr"):
        file = folder / (name + ".log")
        require(
            file.is_file()
            and not file.is_symlink()
            and 0 < file.stat().st_size <= LOG_LIMIT
            and sha_file(file) == digest(observed[name + "Sha256"]),
            f"Wrong Linux lifecycle {name} witness",
        )
    lines = (folder / "stdout.log").read_bytes().splitlines()
    observed_steps = [line.removeprefix(PREFIX) for line in lines if line.startswith(PREFIX)]
    require(
        observed_steps == [step.encode("ascii") for step in STEPS],
        "Missing, duplicate or reordered Linux lifecycle witnesses",
    )
    return {f"{FOLDER}/{name}" for name in (RECORD, "stdout.log", "stderr.log")}, list(STEPS)
