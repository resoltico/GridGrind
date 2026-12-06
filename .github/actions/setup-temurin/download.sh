#!/usr/bin/env bash
# Download the pinned Temurin archive and export its verified identity.
set -euo pipefail
# shellcheck source=release/container-runtime.properties
source release/container-runtime.properties
case "$(uname -m)" in
  x86_64) url="$TEMURIN_AMD64_URL"; checksum="$TEMURIN_AMD64_SHA256" ;;
  aarch64|arm64) url="$TEMURIN_ARM64_URL"; checksum="$TEMURIN_ARM64_SHA256" ;;
  *) echo 'Unsupported managed Linux JDK architecture' >&2; exit 1 ;;
esac
archive="$RUNNER_TEMP/gridgrind-temurin.tar.gz"
curl --fail --silent --show-error --location --retry 2 --connect-timeout 15 --max-time 600 \
  --output "$archive" "$url"
printf '%s  %s\n' "$checksum" "$archive" | sha256sum --check --status
printf 'archive=%s\nversion=%s\n' "$archive" "$TEMURIN_VERSION" >> "$GITHUB_OUTPUT"
