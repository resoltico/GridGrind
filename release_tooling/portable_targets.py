"""Portable release target identities, runtime inputs, routing and publication policy."""

from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
VENDOR_PINS = {
    "temurin": ROOT / "release/container-runtime.properties",
    "liberica": ROOT / "release/windows-runtime.properties",
}
ELF_MACHINES = {"amd64": 62, "arm64": 183}
PE_MACHINES = {"amd64": 0x8664, "arm64": 0xAA64}


@dataclass(frozen=True)
class Target:
    # Desktop evidence and hosted routing are independent contracts.
    system: str
    release: str
    machine: str
    filesystem: str
    goos: str
    goarch: str
    runner: str
    runtime_vendor: str
    runtime_pin_prefix: str
    vendor_arch: str
    java_arch: str
    archive_extension: str
    installer_extension: str
    gated: bool

    @property
    def runtime_pins(self):
        return VENDOR_PINS[self.runtime_vendor]

    @property
    def elf_machine(self):
        return ELF_MACHINES[self.goarch]

    @property
    def pe_machine(self):
        return PE_MACHINES[self.goarch]

    @property
    def uname_machine(self):
        return self.goarch if self.goos == "darwin" else self.java_arch


TARGETS = {
    "macos-arm64": Target(
        system="macOS",
        release=r"15\.\d+(?:\.\d+)?",
        machine="arm64",
        filesystem="apfs",
        goos="darwin",
        goarch="arm64",
        runner="macos-15",
        runtime_vendor="temurin",
        runtime_pin_prefix="TEMURIN_MAC_ARM64_",
        vendor_arch="aarch64",
        java_arch="aarch64",
        archive_extension=".tar.gz",
        installer_extension="",
        gated=False,
    ),
    "linux-x64": Target(
        system="Ubuntu",
        release=r"26\.04(?:\.\d+)?",
        machine="x64",
        filesystem="ext4",
        goos="linux",
        goarch="amd64",
        runner="ubuntu-26.04",
        runtime_vendor="temurin",
        runtime_pin_prefix="TEMURIN_LINUX_AMD64_",
        vendor_arch="x64",
        java_arch="x86_64",
        archive_extension=".tar.gz",
        installer_extension="",
        gated=False,
    ),
    "linux-arm64": Target(
        system="Ubuntu",
        release=r"26\.04(?:\.\d+)?",
        machine="arm64",
        filesystem="ext4",
        goos="linux",
        goarch="arm64",
        runner="ubuntu-26.04-arm",
        runtime_vendor="temurin",
        runtime_pin_prefix="TEMURIN_LINUX_ARM64_",
        vendor_arch="aarch64",
        java_arch="aarch64",
        archive_extension=".tar.gz",
        installer_extension="",
        gated=False,
    ),
    "windows-x64": Target(
        system="Windows 11",
        release="25H2",
        machine="x64",
        filesystem="ntfs",
        goos="windows",
        goarch="amd64",
        runner="windows-2025",
        runtime_vendor="liberica",
        runtime_pin_prefix="LIBERICA_X64_",
        vendor_arch="amd64",
        java_arch="x86_64",
        archive_extension=".zip",
        installer_extension=".exe",
        gated=True,
    ),
    "windows-arm64": Target(
        system="Windows 11",
        release="25H2",
        machine="arm64",
        filesystem="ntfs",
        goos="windows",
        goarch="arm64",
        runner="windows-11-arm",
        runtime_vendor="liberica",
        runtime_pin_prefix="LIBERICA_ARM64_",
        vendor_arch="aarch64",
        java_arch="aarch64",
        archive_extension=".zip",
        installer_extension=".exe",
        gated=True,
    ),
}


def installer_name(target):
    return f"install-gridgrind-{target}{TARGETS[target].installer_extension}"


def asset_names(version, target):
    return f"gridgrind-{version}-{target}{TARGETS[target].archive_extension}", installer_name(target)


def target_job(target):
    return "Qualify portable " + target


def target_role(target):
    return "portable-" + target


def targets_for(*systems):
    return tuple(name for name, target in TARGETS.items() if target.goos in systems)


def publishable_targets():
    return tuple(name for name, target in TARGETS.items() if not target.gated)


def validate_target_selection(names, allowed):
    supplied = tuple(names)
    if not all(isinstance(name, str) and name in allowed for name in supplied) or len(set(supplied)) != len(supplied):
        raise ValueError("Invalid or duplicate release targets")
    return tuple(name for name in allowed if name in supplied)


def validate_publication_targets(names):
    approved = publishable_targets()
    selected = validate_target_selection(names, approved)
    if selected != approved:
        raise ValueError("Publication requires the exact ungated target set")
    return selected


def bootstrap_asset_names(targets):
    selected = validate_target_selection(targets, TARGETS)
    systems = {TARGETS[name].goos for name in selected}
    return tuple(
        filename
        for filename, family in (("install.sh", {"darwin", "linux"}), ("install.ps1", {"windows"}))
        if systems.intersection(family)
    )


def target_matrix(goos, targets=None):
    """Project the approved runner and job names for one OS family."""
    family = targets_for(goos)
    if not family:
        raise ValueError(f"Unknown release OS: {goos}")
    selected = TARGETS if targets is None else validate_target_selection(targets, TARGETS)
    return {
        "include": [
            {
                "target": name,
                "runner": TARGETS[name].runner,
                "arch": TARGETS[name].goarch,
                "job": target_job(name),
            }
            for name in family
            if name in selected
        ]
    }
