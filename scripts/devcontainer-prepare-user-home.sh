#!/usr/bin/env bash
# Ensure devcontainer-managed cache mounts stay writable for the remote user.

set -euo pipefail
# shellcheck source-path=SCRIPTDIR
source "$(cd -P -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)/lib/common.sh"

current_user="$(id -un)"
current_group="$(id -gn)"
home_dir="${HOME:-/home/${current_user}}"

repair_path() {
    local target_path="$1"
    local foreign_entry

    sudo install -d -o "${current_user}" -g "${current_group}" "${target_path}"

    foreign_entry=$(find "${target_path}" ! -user "${current_user}" -print -quit)
    if [[ -n "$foreign_entry" ]]; then
        sudo chown -R "${current_user}:${current_group}" "${target_path}"
    fi
}

repair_path "${home_dir}/.gradle"
repair_path "${home_dir}/.cache"
