#!/usr/bin/env bash
# Install the pinned Linux x64 build of each requested linter.
set -euo pipefail

destination=$1
shift
mkdir -p "$destination"
scratch=$(mktemp -d)
trap 'rm -rf -- "$scratch"' EXIT

fetch() {
    local url=$1 checksum=$2
    curl -q --proto '=https' --proto-redir '=https' --fail --silent --show-error \
        --location --max-redirs 5 --connect-timeout 15 --max-time 120 \
        --output "$scratch/download" "https://github.com/$url"
    printf '%s  %s\n' "$checksum" "$scratch/download" | shasum -a 256 -c
}

for tool in "$@"; do
    case $tool in
        ruff)
            fetch astral-sh/ruff/releases/download/0.17.6/ruff-x86_64-unknown-linux-gnu.tar.gz \
                94b33791f48cd54ab35ad673a443a5c001d3e6d87effeaba9899070b700d45f3
            tar -xzOf "$scratch/download" ruff-x86_64-unknown-linux-gnu/ruff > "$destination/ruff"
            ;;
        shellcheck)
            fetch koalaman/shellcheck/releases/download/v0.12.0/shellcheck-v0.12.0.linux.x86_64.tar.gz \
                11b3672390576d2dc9d7172d52d51a90f917100b07e0f840a1a96bcc6bc9294e
            tar -xzOf "$scratch/download" shellcheck-v0.12.0/shellcheck > "$destination/shellcheck"
            ;;
        actionlint)
            fetch rhysd/actionlint/releases/download/v1.7.12/actionlint_1.7.12_linux_amd64.tar.gz \
                8aca8db96f1b94770f1b0d72b6dddcb1ebb8123cb3712530b08cc387b349a3d8
            tar -xzOf "$scratch/download" actionlint > "$destination/actionlint"
            ;;
        staticcheck)
            fetch dominikh/go-tools/releases/download/2026.2.2/staticcheck_linux_amd64.tar.gz \
                14c081e0f0d05b5a4d4c53fd3d357d4a5af9d20501465fefc9024ee828d3aa5c
            tar -xzOf "$scratch/download" staticcheck/staticcheck > "$destination/staticcheck"
            ;;
        PSScriptAnalyzer)
            fetch PowerShell/PSScriptAnalyzer/releases/download/1.25.0/PSScriptAnalyzer.1.25.0.nupkg \
                14e634c828eb98efb9f40b2918ba90f139ed5eccdf663a2a747736d996995d60
            mv "$scratch/download" "$scratch/PSScriptAnalyzer.zip"
            unzip -q "$scratch/PSScriptAnalyzer.zip" -d "$destination/PSScriptAnalyzer"
            continue
            ;;
        *) printf 'Unknown linter: %s\n' "$tool" >&2; exit 2 ;;
    esac
    chmod +x "$destination/$tool"
done
