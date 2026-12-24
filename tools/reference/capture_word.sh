#!/usr/bin/env bash
# Run the scenarios of tests/host/ in Microsoft Word on a Windows reference host and record them.
#
# Usage: VB_REF_HOST=<ssh-alias> tools/reference/capture_word.sh [--dry-run]
#
# Two separate Word processes must give the same report. The raw captures go to the ignored
# tests/captures/. The observation without names of users or machines goes to
# tests/host/observations/. --dry-run stops before it is written.
# VB_WORD_CLAIM may name the mutex, with {pid} in it, that other programs on the host use to claim
# a Word process.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the SSH alias of the Windows reference host}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
POWERSHELL=/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
WORK="$(mktemp -d "${TMPDIR:-/tmp}/vb-word.XXXXXX")"
REMOTE_DIR=""
cd "$REPO_ROOT"

remote() { ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "$@"; }

remove_remote() {
  [ -z "$REMOTE_DIR" ] || remote "rm -rf '$REMOTE_DIR'" || echo "Could not remove the remote run directory" >&2
  REMOTE_DIR=""
}
trap 'rm -rf "$WORK"; remove_remote' EXIT

mkdir -p "$WORK/modules" tests/captures
# Office stores the name of a module in its first line. The macro of docs/HOSTS.md has none.
{ printf 'Attribute VB_Name = "WordMacro"\n'; cat tests/host/WordMacro.bas; } > "$WORK/modules/WordMacro.bas"
cp tests/host/WordScenarios.bas tests/host/WordHarness.bas "$WORK/modules/"
python3 tools/reference/pack_docm.py -o "$WORK/scenarios.docm" "$WORK"/modules/*.bas

WIN_BASE="$(remote "$POWERSHELL -NoProfile -Command '[Console]::Write(\$env:LOCALAPPDATA)'" | tr -d '\r')"
[ -n "$WIN_BASE" ] || { echo "Could not read LOCALAPPDATA on the reference host" >&2; exit 1; }

run_one() {
  local repeat="$1" run_id="vbword-${STAMP}-$1-$$" win_dir target rc=0
  python3 tools/reference/word_observation.py config --repeat "$repeat" --claim "${VB_WORD_CLAIM:-}" > "$WORK/run-config.json"
  win_dir="${WIN_BASE}\\visualblood-ref\\trusted\\${run_id}"
  target="$(remote "wslpath -u '$win_dir'" | tr -d '\r')"
  case "$target" in
    */visualblood-ref/trusted/"$run_id") REMOTE_DIR="$target" ;;
    *) echo "Unexpected remote run directory" >&2; exit 1 ;;
  esac
  remote "mkdir -p '$REMOTE_DIR'"
  scp -q -o BatchMode=yes tools/reference/word-probe.ps1 "$WORK/scenarios.docm" "$WORK/run-config.json" "$HOST:$REMOTE_DIR/"
  timeout 110s ssh -o BatchMode=yes "$HOST" \
    "$POWERSHELL -NoProfile -ExecutionPolicy Bypass -File '${win_dir}\\word-probe.ps1' -RunDir '$win_dir' -Launch" || rc=$?
  [ "$rc" -eq 0 ] || { echo "Word capture $repeat failed (exit $rc)" >&2; exit "$rc"; }
  scp -q -o BatchMode=yes "$HOST:$REMOTE_DIR/capture.json" "tests/captures/word-${STAMP}-${repeat}.json"
  remove_remote
}

run_one run-1
run_one run-2
python3 tools/reference/word_observation.py record "$@" \
  "tests/captures/word-${STAMP}-run-1.json" "tests/captures/word-${STAMP}-run-2.json"
