#!/usr/bin/env bash

usage() {
    cat <<'HELP'
Test, build, and publish vba to PyPI using uv, then push to GitHub.

Usage:
    bash publish.sh [-n]
    -n, --dry-run    Check, test, and build only; nothing is changed or uploaded.
    -h, --help       Show this help and exit.

Notes:
    1. Bumps the version with legacy rollover (0.1.9 -> 0.2.0), and publishes a fresh
       sdist and universal wheel.
    2. Uses UV_PUBLISH_TOKEN, otherwise ~/.pypirc [pypi] token credentials.
    3. Before uploading, requires the tests to pass and main to contain origin/main.
    4. After upload, stages all changes, commits, pushes origin/main over SSH, and runs the
       published version once. Requires uv and Git.
    5. Publish.app runs this script without options: a double-click is a real release.
    6. Failures stop the release. A failure before the upload restores the version.
       An uploaded version cannot be rolled back.

Example:
    bash /path/to/vba/publish.sh --dry-run
HELP
}

dry=()
case "${1:-}" in
    -h|--help)
        usage
        exit 0
        ;;
    -n|--dry-run)
        dry=(--dry-run)
        shift
        ;;
    "")
        ;;
    *)
        usage >&2
        exit 2
        ;;
esac
if (( $# > 0 )); then
    usage >&2
    exit 2
fi

csd="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)" || exit 1
cd "$csd" || exit 1
export PYTHONDONTWRITEBYTECODE=1
export PYTHONUNBUFFERED=1
export PATH="$PATH:$HOME/.local/bin:/opt/homebrew/bin:/usr/local/bin"

set -e -o pipefail
stage="checking prerequisites"
trap 'status=$?; printf "Release failed while %s (exit %s). Any completed PyPI upload remains published.\n" "$stage" "$status" >&2; exit "$status"' ERR
for required in uv git; do
    if ! command -v "$required" >/dev/null 2>&1; then
        printf 'Required command not found: %s\n' "$required" >&2
        exit 1
    fi
done

stage="checking Git"
if [[ "$(git branch --show-current)" != main ]]; then
    printf 'Not on main; nothing was released.\n' >&2
    exit 1
fi
git fetch --quiet origin main
if ! git merge-base --is-ancestor origin/main HEAD; then
    printf 'origin/main has commits that are not here: pull first; nothing was released.\n' >&2
    exit 1
fi

stage="testing"
uv run --no-project --with-editable . --with pytest pytest -q -p no:cacheprovider

stage="preparing, building, or uploading the release"
uv run --no-project --python '>=3.11' "$csd/scripts/publish.py" "${dry[@]}"
if (( ${#dry[@]} )); then
    printf 'Changes the release would commit:\n'
    git status --short
    exit 0
fi

ver="$(uv version --short)"
stage="staging release changes (PyPI upload already completed)"
git add -A
stage="committing release changes (PyPI upload already completed)"
git commit -m "$ver"
stage="pushing origin/main (PyPI upload already completed)"
git push origin main

stage="running the published version (PyPI upload already completed)"
for wait in 5 10 20 30 0; do
    if uvx --quiet --refresh-package vba "vba@$ver" --version 2>/dev/null; then
        printf 'Done.\n'
        exit 0
    fi
    sleep "$wait"
done
printf 'vba %s is uploaded and pushed, but PyPI does not serve it yet.\n' "$ver" >&2
exit 1
