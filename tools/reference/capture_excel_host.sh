#!/usr/bin/env bash
# Capture Microsoft Excel 7.1 host scenarios from tests/host/excel/ on a Windows reference host.
# Runs two independent Excel sessions, verifies byte-for-byte agreement, and writes a sanitized
# schema-1 observation to tests/host/observations/excel-win64-<locale>.json.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the Windows reference SSH host alias}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
EXCEL_DIR="$REPO_ROOT/tests/host/excel"
CAPTURES_DIR="$REPO_ROOT/tests/captures"
PS_SCRIPT="$REPO_ROOT/tools/reference/excel-probe.ps1"
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
WORK="$(mktemp -d "${TMPDIR:-/tmp}/vb-excel-host.XXXXXX")"
REMOTE_DIR=""
cd "$REPO_ROOT"

remote() { ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "$@"; }
remove_remote() { [ -z "$REMOTE_DIR" ] || remote "rm -rf '$REMOTE_DIR'" || true; REMOTE_DIR=""; }
trap 'rm -rf "$WORK"; remove_remote' EXIT

mkdir -p "$WORK/mods" "$CAPTURES_DIR"
cp "$EXCEL_DIR/ExcelScenarios.bas" "$EXCEL_DIR/ExcelScenarios2.bas" "$EXCEL_DIR/ExcelHarness.bas" "$WORK/mods/"

# Generate a tiny entry module passing the scenario list from scenarios.json.
python3 - "$EXCEL_DIR/scenarios.json" "$WORK/mods/RunEntry.bas" <<'PY'
import json, sys
from pathlib import Path
sc = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))["scenarios"]
joined = "|".join(s["entry"] for s in sc)
# Split into short VBA string chunks to stay well under line length limits.
chunks = [joined[i:i+120] for i in range(0, len(joined), 120)]
lines = ['Attribute VB_Name = "RunEntry"', 'Option Explicit', 'Public Function RunAll() As String', '    Dim s As String']
for idx, ch in enumerate(chunks):
    op = "s = " if idx == 0 else "s = s & "
    lines.append(f'    {op}"{ch}"')
lines.append('    RunAll = ExcelHarness.RunAllScenarios(s)')
lines.append('End Function')
Path(sys.argv[2]).write_text("\n".join(lines) + "\n", encoding="utf-8")
PY

python3 tools/reference/pack_xlsm.py -o "$WORK/ExcelHostScenarios.xlsm" \
  "$WORK/mods/ExcelScenarios.bas" "$WORK/mods/ExcelScenarios2.bas" "$WORK/mods/ExcelHarness.bas" "$WORK/mods/RunEntry.bas"

WIN_BASE="$(remote '/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -Command "[Console]::Write(\$env:LOCALAPPDATA)"' | tr -d '\r')"

run_one() {
  local repeat="$1"
  local rid="vbexhost-${STAMP}-${repeat}-$$"
  local wdir="${WIN_BASE}\\visualblood-ref\\trusted\\${rid}"
  local udir
  udir="$(remote "wslpath -u '${wdir}'" | tr -d '\r')"
  REMOTE_DIR="$udir"
  remote "mkdir -p '$udir'"

  cat > "$WORK/run-inner.ps1" <<'PSEOF'
param([Parameter(Mandatory = $true)][string]$RunDir, [Parameter(Mandatory = $true)][string]$RepeatId)
$log = Join-Path $RunDir "run.log"
$out = Join-Path $RunDir "capture.json"
$done = Join-Path $RunDir "done.flag"
try {
  & (Join-Path $RunDir "excel-probe.ps1") `
    -WorkbookPath (Join-Path $RunDir "ExcelHostScenarios.xlsm") `
    -Entry "RunEntry.RunAll" `
    -OutJson $out `
    -CaseId "excel-host-scenarios" `
    -RepeatId $RepeatId `
    -CanonicalSha256 "0000" `
    -SourceRevision "head" `
    -LineEndingConversion "lf-to-crlf" *> $log
  if ($LASTEXITCODE -and $LASTEXITCODE -ne 0) { "FAIL:$LASTEXITCODE" | Set-Content -LiteralPath $done -Encoding UTF8 }
  else { "OK" | Set-Content -LiteralPath $done -Encoding UTF8 }
} catch {
  $_.Exception.ToString() | Add-Content -LiteralPath $log -Encoding UTF8
  "FAIL:1" | Set-Content -LiteralPath $done -Encoding UTF8
}
PSEOF

  cat > "$WORK/launch.ps1" <<'PSEOF'
param([Parameter(Mandatory = $true)][string]$RunDir, [Parameter(Mandatory = $true)][string]$RepeatId)
$ErrorActionPreference = 'Stop'
$done = Join-Path $RunDir "done.flag"
$taskName = "VBExHost-" + [guid]::NewGuid().ToString("N").Substring(0, 8)
$inner = Join-Path $RunDir "run-inner.ps1"
$action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$inner`" -RunDir `"$RunDir`" -RepeatId `"$RepeatId`""
$trigger = New-ScheduledTaskTrigger -Once -At ((Get-Date).AddMinutes(10))
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 4)
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force | Out-Null
try {
  Start-ScheduledTask -TaskName $taskName
  $deadline = (Get-Date).AddSeconds(180)
  while (-not (Test-Path -LiteralPath $done) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 300 }
  if (-not (Test-Path -LiteralPath $done)) {
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    "TIMEOUT" | Set-Content -LiteralPath $done -Encoding UTF8
  }
} finally {
  Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
}
PSEOF

  scp -q "$WORK/ExcelHostScenarios.xlsm" "$PS_SCRIPT" "$WORK/run-inner.ps1" "$WORK/launch.ps1" "${HOST}:${udir}/"
  remote "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -ExecutionPolicy Bypass -File '${wdir}\\launch.ps1' -RunDir '${wdir}' -RepeatId '${repeat}'"
  local status
  status="$(remote "cat '$udir/done.flag' 2>/dev/null" | tr -d '\r\357\273\277')"
  if [ "$status" != "OK" ]; then
    echo "Excel host capture $repeat failed ($status):" >&2
    remote "cat '$udir/run.log' 2>/dev/null || true" >&2
    exit 1
  fi
  scp -q "${HOST}:${udir}/capture.json" "$CAPTURES_DIR/excel-host-${STAMP}-${repeat}.json"
  remove_remote
}

run_one run-1
run_one run-2
python3 tools/reference/excel_host_observation.py record "$@" \
  "$CAPTURES_DIR/excel-host-${STAMP}-run-1.json" \
  "$CAPTURES_DIR/excel-host-${STAMP}-run-2.json"
