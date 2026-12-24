#!/bin/sh
# Build vb98.exe from the last commit on a Windows machine and check it there.
#
# Usage: VB_REF_HOST=<ssh-alias> tools/check-vb98-windows.sh [--interactive] [--keep]
#
# The first stage draws three scenes on the graphics card without a window. --interactive also opens
# the real window on the desktop of the signed-in user for about half a minute, presses its buttons,
# and fails when it does not answer for 500 ms. It waits up to two minutes for a moment in which
# nobody uses the machine, and only then tries the real keyboard and mouse.
#
# The build is removed at the end, unless it was there before or --keep is given.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
HOST="${VB_REF_HOST:?Set VB_REF_HOST to the SSH alias of the Windows reference host}"
cd "$REPO_ROOT"

keep=0
interactive=
for option in "$@"; do
    case "$option" in
        --interactive) interactive=--interactive ;;
        --keep) keep=1 ;;
        *) echo "Unknown option $option" >&2; exit 2 ;;
    esac
done

# The names of the builds on that machine.
builds() {
    # shellcheck disable=SC2016
    ssh -n -o BatchMode=yes -o ConnectTimeout=15 "$HOST" 'base="$(/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -Command "[Console]::Write(\$env:LOCALAPPDATA)" </dev/null | tr -d "\r")\\visualblood-ref"
folder="$(wslpath -u "$base")/src"
'"$1"
}

before="$(builds '[ ! -d "$folder" ] || ls "$folder"')"
log="$(mktemp "${TMPDIR:-/tmp}/vb98-build.XXXXXX")"
build=
finish() {
    rm -f "$log"
    [ "$keep" -eq 0 ] && [ -n "$build" ] || return 0
    case "$before" in *"$build"*) return 0 ;; esac
    builds "rm -r -- \"\$folder/$build\"" || echo "The build $build could not be removed" >&2
}
trap finish EXIT

tools/build-vb98-native.sh --windows > "$log" 2>&1 || { cat "$log" >&2; exit 1; }
grep -E '^(vb98.exe: |SHA-256: )' "$log"
build="$(sed -n 's|^Folder: src/\(vb98-[0-9a-f]*\)$|\1|p' "$log")"
[ -n "$build" ] || { echo "The build has no folder" >&2; exit 1; }
# shellcheck disable=SC2086
python3 tools/check_vb98_windows.py "src/$build" $interactive
