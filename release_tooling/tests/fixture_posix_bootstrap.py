"""Render the production POSIX template for lint or offline ARM64 qualification."""

import argparse
import hashlib
from pathlib import Path

from release_tooling.portable_bootstrap import SYSTEMS, format_bootstrap
from release_tooling.portable_targets import asset_names


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", default="0.0.0")
    parser.add_argument("--arm64-assets", type=Path)
    args = parser.parse_args()
    verified = {}
    for target, (_, platform) in SYSTEMS.items():
        archive, installer = asset_names(args.version, target)
        values = {"platform": platform}
        for role, name in (("helper", installer), ("package", archive)):
            if target == "linux-arm64" and args.arm64_assets is not None:
                asset = args.arm64_assets / name
                size = asset.stat().st_size
                with asset.open("rb") as stream:
                    digest = hashlib.file_digest(stream, "sha256").hexdigest()
            else:
                size, digest = 1, "0" * 64
            values.update({role: name, f"{role}_size": str(size), f"{role}_sha": digest})
        verified[target] = values
    print(format_bootstrap(args.version, verified), end="")


if __name__ == "__main__":
    main()
