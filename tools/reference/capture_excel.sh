#!/usr/bin/env bash
# Capture reviewed VBA probe observations from Microsoft Excel on a Windows reference host.
# Runs two independent Excel sessions, verifies they agree byte-for-byte, stores raw captures
# under gitignored tests/captures/, and writes a sanitized reviewed observation JSON.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the Windows reference SSH host alias}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
MODULE_REL="tests/probes/VbaProbes.bas"
ENTRY="VbaProbes.ProbeReport"
CASE_ID="vba-probes-composite"
PREDICTED_FILE="$REPO_ROOT/tests/probes/predicted.txt"
CAPTURES_DIR="$REPO_ROOT/tests/captures"
OBS_DIR="$REPO_ROOT/tests/probes/observations"
PS_SCRIPT="$REPO_ROOT/tools/reference/excel-probe.ps1"
PACKER_SCRIPT="$REPO_ROOT/tools/reference/pack_xlsm.py"

cd "$REPO_ROOT"

SOURCE_REV="$(git rev-parse HEAD)"
RUNNER_REV="$(git hash-object "$PS_SCRIPT")"
PACKER_REV="$(git hash-object "$PACKER_SCRIPT")"
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
WORK_TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-ref-capture.XXXXXX")"
trap 'rm -rf "$WORK_TMP"' EXIT

# Extract canonical reviewed bytes from Git HEAD (never arbitrary working-tree edits).
git show "HEAD:$MODULE_REL" > "$WORK_TMP/canonical.bas"
CANONICAL_SHA256="$(sha256sum "$WORK_TMP/canonical.bas" | awk '{print $1}')"

# Ensure CRLF for Office VBA source storage, recording whether conversion occurred.
python3 -c '
import pathlib, sys
raw = pathlib.Path(sys.argv[1]).read_bytes()
crlf = raw.replace(b"\r\n", b"\n").replace(b"\r", b"\n").replace(b"\n", b"\r\n")
pathlib.Path(sys.argv[2]).write_bytes(crlf)
print("unchanged" if raw == crlf else "lf_to_crlf")
' "$WORK_TMP/canonical.bas" "$WORK_TMP/VbaProbes.bas" > "$WORK_TMP/eol_mode.txt"
EOL_MODE="$(cat "$WORK_TMP/eol_mode.txt")"

# Pack reviewed module into a minimal .xlsm workbook (VBA/_VBA_PROJECT Version=0xFFFF).
python3 "$PACKER_SCRIPT" -o "$WORK_TMP/VbaProbes.xlsm" "$WORK_TMP/VbaProbes.bas"

mkdir -p "$CAPTURES_DIR" "$OBS_DIR"

run_one() {
  local repeat_id="$1"
  local out_local="$CAPTURES_DIR/${CASE_ID}-${STAMP}-${repeat_id}.json"
  local remote_run_id="vbref-${STAMP}-${repeat_id}-$$"

  # Stage into an isolated per-run directory inside the scoped Excel Trusted Location.
  local win_base
  win_base="$(ssh -o BatchMode=yes "$HOST" '/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -Command "[Console]::Write(\$env:LOCALAPPDATA)"')"
  win_base="${win_base//$'\r'/}"
  local win_run_dir="${win_base}\\visualblood-ref\\trusted\\${remote_run_id}"
  local wsl_base
  wsl_base="$(ssh -o BatchMode=yes "$HOST" "wslpath -u '${win_run_dir}'")"
  wsl_base="${wsl_base//$'\r'/}"

  ssh -o BatchMode=yes "$HOST" "mkdir -p '$wsl_base'"

  cat > "$WORK_TMP/run-inner.ps1" <<'PSEOF'
param([Parameter(Mandatory = $true)][string]$RunDir)
$log = Join-Path $RunDir "run.log"
$out = Join-Path $RunDir "capture.json"
$done = Join-Path $RunDir "done.flag"
$cfg = Get-Content -LiteralPath (Join-Path $RunDir "run-config.json") -Encoding UTF8 | ConvertFrom-Json
try {
  & (Join-Path $RunDir "excel-probe.ps1") `
    -WorkbookPath (Join-Path $RunDir "VbaProbes.xlsm") `
    -Entry $cfg.entry `
    -OutJson $out `
    -CaseId $cfg.case_id `
    -RepeatId $cfg.repeat_id `
    -CanonicalSha256 $cfg.canonical_sha256 `
    -SourceRevision $cfg.source_revision `
    -LineEndingConversion $cfg.line_ending_conversion *> $log
  if ($LASTEXITCODE -and $LASTEXITCODE -ne 0) {
    "FAIL:$LASTEXITCODE" | Set-Content -LiteralPath $done -Encoding UTF8
  } else {
    "OK" | Set-Content -LiteralPath $done -Encoding UTF8
  }
} catch {
  $_.Exception.ToString() | Add-Content -LiteralPath $log -Encoding UTF8
  "FAIL:1" | Set-Content -LiteralPath $done -Encoding UTF8
}
PSEOF

  cat > "$WORK_TMP/launch-run.ps1" <<'PSEOF'
param([Parameter(Mandatory = $true)][string]$RunDir)
$ErrorActionPreference = 'Stop'
$log = Join-Path $RunDir "run.log"
$done = Join-Path $RunDir "done.flag"
$inner = Join-Path $RunDir "run-inner.ps1"

if ([System.Diagnostics.Process]::GetCurrentProcess().SessionId -ne 0) {
  & $inner -RunDir $RunDir
  if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log }
  $status = if (Test-Path -LiteralPath $done) { (Get-Content -LiteralPath $done -Raw).Trim() } else { "FAIL:1" }
  if ($status -ne "OK") { exit 1 }
  exit 0
}

# SSH lands in non-interactive Session 0 where Excel cannot reliably open workbooks.
# Run the staged script in the active interactive user session via a one-shot task.
$taskName = "vbref-" + [guid]::NewGuid().ToString("N").Substring(0, 12)
$action = New-ScheduledTaskAction `
  -Execute "powershell.exe" `
  -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$inner`" -RunDir `"$RunDir`""
$principal = New-ScheduledTaskPrincipal `
  -UserId "$env:USERDOMAIN\$env:USERNAME" `
  -LogonType Interactive `
  -RunLevel Limited
Register-ScheduledTask -TaskName $taskName -Action $action -Principal $principal -Force | Out-Null
try {
  Start-ScheduledTask -TaskName $taskName
  for ($i = 0; $i -lt 60; $i++) {
    if (Test-Path -LiteralPath $done) { break }
    Start-Sleep -Seconds 1
  }
  if (-not (Test-Path -LiteralPath $done)) {
    Stop-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue
    Write-Error "Interactive capture timed out waiting for completion flag."
    if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log }
    exit 124
  }
  if (Test-Path -LiteralPath $log) { Get-Content -LiteralPath $log }
  $status = (Get-Content -LiteralPath $done -Raw).Trim()
  if ($status -ne "OK") {
    Write-Error "Interactive capture reported status: $status"
    exit 1
  }
} finally {
  Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue
}
PSEOF

  python3 -c '
import json, pathlib, sys
cfg = {
    "entry": sys.argv[2],
    "case_id": sys.argv[3],
    "repeat_id": sys.argv[4],
    "canonical_sha256": sys.argv[5],
    "source_revision": sys.argv[6],
    "line_ending_conversion": sys.argv[7],
}
pathlib.Path(sys.argv[1]).write_text(json.dumps(cfg, indent=2) + "\n", encoding="utf-8")
' "$WORK_TMP/run-config.json" "$ENTRY" "$CASE_ID" "$repeat_id" "$CANONICAL_SHA256" "$SOURCE_REV" "$EOL_MODE"

  scp -q -o BatchMode=yes \
    "$PS_SCRIPT" \
    "$WORK_TMP/VbaProbes.xlsm" \
    "$WORK_TMP/run-config.json" \
    "$WORK_TMP/run-inner.ps1" \
    "$WORK_TMP/launch-run.ps1" \
    "${HOST}:${wsl_base}/"

  local rc=0
  timeout 90s ssh -o BatchMode=yes "$HOST" \
    "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -ExecutionPolicy Bypass -File '${win_run_dir}\\launch-run.ps1' -RunDir '${win_run_dir}'" \
    || rc=$?

  if [ "$rc" -eq 0 ]; then
    scp -q -o BatchMode=yes "${HOST}:${wsl_base}/capture.json" "$out_local"
  fi
  ssh -o BatchMode=yes "$HOST" "rm -rf '$wsl_base'" || true

  if [ "$rc" -ne 0 ]; then
    echo "Reference capture $repeat_id failed (exit $rc)" >&2
    exit "$rc"
  fi
  echo "Saved raw capture: $out_local"
}

run_one "run-1"
run_one "run-2"

CAP1="$CAPTURES_DIR/${CASE_ID}-${STAMP}-run-1.json"
CAP2="$CAPTURES_DIR/${CASE_ID}-${STAMP}-run-2.json"

python3 -c '
import json, pathlib, sys

c1 = json.loads(pathlib.Path(sys.argv[1]).read_text(encoding="utf-8-sig"))
c2 = json.loads(pathlib.Path(sys.argv[2]).read_text(encoding="utf-8-sig"))
predicted = pathlib.Path(sys.argv[3]).read_text(encoding="utf-8").splitlines()
obs_dir = pathlib.Path(sys.argv[4])
runner_rev = sys.argv[5]
packer_rev = sys.argv[6]

if c1["outcome"] != "returned":
    sys.exit("run-1 did not return")
if c2["outcome"] != "returned":
    sys.exit("run-2 did not return")
if c1["result"]["raw_value"] != c2["result"]["raw_value"]:
    sys.exit("run-1 and run-2 raw_value differ!")
if c1["environment"] != c2["environment"]:
    sys.exit("run-1 and run-2 environment differ!")

env = c1["environment"]
arch = "win64" if env["process_arch"] == "x64" else "win32"
locale = env["locale"]
profile = f"vba71-{arch}-excel-{locale}"
rows = c1["result"]["rows"]

print("=== Verified 2 independent Excel captures agree ===")
print(f"Profile: {profile}")
print(
    "Office:  {} {} (Excel {} build {}, {})".format(
        env["host_product"],
        env["office_file_version"],
        env["excel_version"],
        env["excel_build"],
        env["process_arch"],
    )
)
print("VBA:     {}".format(env["vba_engine_version"]))
print(
    "OS:      Windows {}, locale={}, ui_lcid={}, tz={}".format(
        env["os_version"],
        locale,
        env["ui_language_lcid"],
        env["time_zone"],
    )
)
print("Rows:    {} (ends_with_crlf={})".format(len(rows), c1["result"]["ends_with_crlf"]))

mismatches = 0
for i in range(max(len(rows), len(predicted))):
    r = rows[i] if i < len(rows) else None
    p_row = predicted[i] if i < len(predicted) else None
    if r == p_row:
        print(f"  MATCH  [{i + 1}] {r}")
    else:
        mismatches += 1
        print(f"  DIFF   [{i + 1}] observed={r!r} predicted={p_row!r}")

obs = {
    "schema": 1,
    "kind": "observation",
    "case": c1["case"],
    "entry": c1["entry"],
    "profile": profile,
    "outcome": c1["outcome"],
    "source": c1["source"],
    "reference": {
        "host_product": env["host_product"],
        "office_file_version": env["office_file_version"],
        "excel_version": env["excel_version"],
        "excel_build": env["excel_build"],
        "process_arch": env["process_arch"],
        "vba_engine_version": env["vba_engine_version"],
        "os_version": env["os_version"],
        "locale": env["locale"],
        "ui_language_lcid": env["ui_language_lcid"],
        "calendar": env["calendar"],
        "time_zone": env["time_zone"],
    },
    "capture": {
        "method": c1["capture_method"],
        "runner_blob_sha1": runner_rev,
        "packer_blob_sha1": packer_rev,
        "repeats_verified": 2,
        "repeat_ids": [c1["repeat_id"], c2["repeat_id"]],
        "captured_at_utc": [c1["captured_at_utc"], c2["captured_at_utc"]],
        "reviewed_origin": "tests/probes/VbaProbes.bas",
    },
    "result": {
        "type": c1["result"]["type"],
        "ends_with_crlf": c1["result"]["ends_with_crlf"],
        "rows": rows,
    },
}

out_path = obs_dir / f"{profile}.json"
out_path.write_text(json.dumps(obs, indent=2) + "\n", encoding="utf-8")
print(f"Wrote sanitized observation: {out_path} (mismatches vs predicted.txt: {mismatches})")
' "$CAP1" "$CAP2" "$PREDICTED_FILE" "$OBS_DIR" "$RUNNER_REV" "$PACKER_REV"
