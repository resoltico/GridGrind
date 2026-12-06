"""Required portable release cells and their public asset names."""

from dataclasses import dataclass


@dataclass(frozen=True)
class Target:
    system: str
    release: str
    machine: str
    filesystem: str
    archive_extension: str
    installer_extension: str


TARGETS = {
    "macos-arm64": Target("macOS", r"15\.\d+(?:\.\d+)?", "arm64", "apfs", ".tar.gz", ".sh"),
    "linux-x64": Target("Ubuntu", r"26\.04(?:\.\d+)?", "x64", "ext4", ".tar.gz", ""),
    "linux-arm64": Target("Ubuntu", r"26\.04(?:\.\d+)?", "arm64", "ext4", ".tar.gz", ""),
    "windows-x64": Target("Windows 11", "25H2", "x64", "ntfs", ".zip", ".exe"),
    "windows-arm64": Target("Windows 11", "25H2", "arm64", "ntfs", ".zip", ".exe"),
}


def asset_names(version, target):
    cell = TARGETS[target]
    return (
        f"gridgrind-{version}-{target}{cell.archive_extension}",
        f"install-gridgrind-{target}{cell.installer_extension}",
    )


def target_job(target):
    if target == "macos-arm64":
        return "Qualify Apple Silicon and seal delivery"
    return "Qualify portable " + target


def target_role(target):
    return "portable-" + target
