#!/usr/bin/env bash
# Report whether a commit range changes the contributor image or its check inputs.
set -euo pipefail

base=$1
head=$2
if [[ -z "$base" || "$base" == 0000000000000000000000000000000000000000 ]]; then
    echo "changed=true"
    exit 0
fi

if git diff --quiet --end-of-options "$base" "$head" -- \
    .devcontainer .dockerignore Dockerfile .github/workflows/ci.yml .github/checks \
    .github/actions/setup-temurin release_tooling pyproject.toml release/container-runtime.properties \
    scripts/lib/common.sh scripts/devcontainer-prepare-user-home.sh \
    gradle gradle.properties gradlew settings.gradle.kts settings-gradle.lockfile \
    ':(glob)**/build.gradle.kts' ':(glob)**/gradle.lockfile' \
    cli/src/test/java/dev/erst/gridgrind/cli/golden; then
    echo "changed=false"
else
    result=$?
    if [[ "$result" != 1 ]]; then
        exit "$result"
    fi
    echo "changed=true"
fi
