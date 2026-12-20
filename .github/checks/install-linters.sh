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
            fetch astral-sh/ruff/releases/download/0.17.8/ruff-x86_64-unknown-linux-gnu.tar.gz \
                eb8f0373b712c82e328f85665d1db98ca3442c7e3a7bf6ba64bc9cbaaf94d5d5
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
        action-validator)
            fetch mpalmer/action-validator/releases/download/v0.9.0/action-validator_linux_amd64 \
                9f42f94fca5b8d04c13bccfbb331104b37a9250650d89ae58dc888d46206f9b9
            cp "$scratch/download" "$destination/action-validator"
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
