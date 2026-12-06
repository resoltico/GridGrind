"""Reject Microsoft runtime DLLs in GridGrind Windows packages."""

import re
import zipfile
from pathlib import PurePosixPath

from release_tooling.portable_archive import MAX_MEMBERS, require

CRT_NAME = re.compile(
    r"(?:api-ms-win-|ext-ms-win-|ucrt|msvcp|msvcr|vcruntime|vccorlib|concrt|vcomp|mfc|atl)[a-z0-9_-]*\.dll",
    re.ASCII | re.IGNORECASE,
)


def require_system_crt(names):
    for name in names:
        require(
            not CRT_NAME.fullmatch(PurePosixPath(name.replace("\\", "/")).name),
            f"Microsoft runtime DLL must come from the Windows system directory: {name}",
        )


def check_archive(archive):
    with zipfile.ZipFile(archive) as source:
        members = source.infolist()
        require(len(members) <= MAX_MEMBERS, "Windows package ZIP contains excessive entries")
        require_system_crt(member.filename for member in members)
