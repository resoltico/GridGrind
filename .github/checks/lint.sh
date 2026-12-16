#!/usr/bin/env bash
# Run a source gate and its intentional failing example with tools on PATH.
set -euo pipefail

scratch=$(mktemp -d)
trap 'rm -rf -- "$scratch"' EXIT

expect_diagnostic() {
    local diagnostic=$1
    shift
    if "$@" > "$scratch/diagnostic" 2>&1; then
        printf 'Unexpected success: %s\n' "$*" >&2
        return 1
    fi
    cat "$scratch/diagnostic"
    grep -Fq -- "$diagnostic" "$scratch/diagnostic"
}

require_gofmt() {
    local unformatted
    unformatted=$(gofmt -l "$@") || return
    if [[ -n "$unformatted" ]]; then
        printf 'Go formatting differs: %s\n' "$unformatted" >&2
        return 1
    fi
}

check_go_module() (
    cd "$1"
    go vet ./...
    staticcheck ./...
)

case $1 in
    python)
        printf 'print(undefined_name)\n' > "$scratch/bad.py"
        expect_diagnostic F821 ruff check "$scratch/bad.py"
        printf 'x=[1,2]\n' > "$scratch/bad.py"
        expect_diagnostic 'File would be reformatted' ruff format --check "$scratch/bad.py"
        ruff check release_tooling
        ruff format --check release_tooling
        ;;
    shell)
        cat > "$scratch/bad.sh" <<'SH'
#!/bin/sh
printf '%s\n' $1
SH
        expect_diagnostic SC2086 shellcheck "$scratch/bad.sh"
        python3 -B -m release_tooling.tests.fixture_posix_bootstrap > "$scratch/install.sh"
        shellcheck --external-sources "$scratch/install.sh"
        # The unrendered template has no target arms or asset pins. The renderer above checks it.
        git ls-files -z -- '*.sh' 'release/portable-*/gridgrind' ':!release/portable-posix/install.sh' |
            xargs -0 shellcheck --external-sources
        ;;
    workflow)
        shellcheck=$(command -v shellcheck)
        cat > "$scratch/bad.yml" <<'YAML'
name: Runner label check
on: push
jobs:
  lint:
    runs-on: not-a-runner
    steps:
      - run: echo ok
YAML
        expect_diagnostic '[runner-label]' actionlint -shellcheck "$shellcheck" -config-file .github/actionlint.yaml "$scratch/bad.yml"
        cat > "$scratch/bad.yml" <<'YAML'
name: Workflow shell check
on: push
jobs:
  lint:
    runs-on: ubuntu-26.04
    steps:
      - run: printf '%s\n' $RUNNER_TEMP
YAML
        expect_diagnostic SC2086 actionlint -shellcheck "$shellcheck" -config-file .github/actionlint.yaml "$scratch/bad.yml"
        actionlint -shellcheck "$shellcheck"
        cat > "$scratch/action.yml" <<'YAML'
name: Composite shell check
description: A composite run step must declare its shell.
runs:
  using: composite
  steps:
    - run: echo ok
YAML
        expect_diagnostic '/runs/steps/0/shell' action-validator "$scratch/action.yml"
        git ls-files -z -- ':(glob)**/action.yml' ':(glob)**/action.yaml' |
            xargs -0 action-validator
        ;;
    go)
        printf 'package fixture\nfunc unformatted( ){}\n' > "$scratch/bad.go"
        expect_diagnostic 'Go formatting differs' require_gofmt "$scratch/bad.go"
        rm "$scratch/bad.go"
        printf 'module example.com/fixture\n' > "$scratch/go.mod"
        cat > "$scratch/vet.go" <<'GO'
package fixture

import "fmt"

func InvalidFormat() {
    fmt.Printf("%d", "not a number")
}
GO
        expect_diagnostic 'wrong type string' go -C "$scratch" vet ./...
        rm "$scratch/vet.go"
        cat > "$scratch/staticcheck.go" <<'GO'
package fixture

func unused() {}
GO
        expect_diagnostic 'U1000' staticcheck "$scratch/staticcheck.go"

        require_gofmt release
        GOOS=darwin GOARCH=arm64 CGO_ENABLED=0 check_go_module release/installer
        for arch in amd64 arm64; do
            GOOS=linux GOARCH="$arch" CGO_ENABLED=0 check_go_module release/installer
            GOOS=windows GOARCH="$arch" CGO_ENABLED=0 check_go_module release/installer
        done
        ;;
    *) printf 'Unknown lint gate: %s\n' "$1" >&2; exit 2 ;;
esac
