#!/usr/bin/env bash
# Capture 64-bit Microsoft Excel 7.1 File I/O ground truth from tests/host/fileio/FileIoScenarios.bas
# in two independent runs, verify byte-for-byte agreement, and record a sanitized JSON observation.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the Windows reference SSH host alias}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
FILEIO_BAS="$REPO_ROOT/tests/host/fileio/FileIoScenarios.bas"
OBS_OUT="$REPO_ROOT/tests/host/observations/fileio-win64-excel-en-SG.json"
PS_SCRIPT="$REPO_ROOT/tools/reference/excel-probe.ps1"
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
WORK="$(mktemp -d "${TMPDIR:-/tmp}/vb-fileio-cap.XXXXXX")"
REMOTE_DIR=""
cd "$REPO_ROOT"

remote() { ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "$@"; }
remove_remote() { [ -z "$REMOTE_DIR" ] || remote "rm -rf '$REMOTE_DIR'" || true; REMOTE_DIR=""; }
trap 'rm -rf "$WORK"; remove_remote' EXIT

WIN_BASE="$(remote '/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -Command "[Console]::Write(\$env:LOCALAPPDATA)"' | tr -d '\r')"

run_one() {
  local repeat="$1"
  local rid="vbfileio-${STAMP}-${repeat}-$$"
  local wdir="${WIN_BASE}\\visualblood-ref\\trusted\\${rid}"
  local sandbox="${wdir}\\sandbox"
  local udir
  udir="$(remote "wslpath -u '${wdir}'" | tr -d '\r')"
  REMOTE_DIR="$udir"
  remote "mkdir -p '$udir/sandbox'"

  cat > "$WORK/RunEntry.bas" <<VBAEOF
Attribute VB_Name = "RunEntry"
Option Explicit
Public Function RunAll() As String
    RunAll = FileIoScenarios.RunAll("${sandbox}")
End Function
VBAEOF

  python3 tools/reference/pack_xlsm.py -o "$WORK/FileIoScenarios.xlsm" \
    "$FILEIO_BAS" "$WORK/RunEntry.bas"

  cat > "$WORK/run-inner.ps1" <<'PSEOF'
param([Parameter(Mandatory = $true)][string]$RunDir, [Parameter(Mandatory = $true)][string]$RepeatId)
$log = Join-Path $RunDir "run.log"
$out = Join-Path $RunDir "capture.json"
$done = Join-Path $RunDir "done.flag"
try {
  & (Join-Path $RunDir "excel-probe.ps1") `
    -WorkbookPath (Join-Path $RunDir "FileIoScenarios.xlsm") `
    -Entry "RunEntry.RunAll" `
    -OutJson $out `
    -CaseId "fileio-excel-scenarios" `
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
$taskName = "VBFileIO-" + [guid]::NewGuid().ToString("N").Substring(0, 8)
$inner = Join-Path $RunDir "run-inner.ps1"
$action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$inner`" -RunDir `"$RunDir`" -RepeatId `"$RepeatId`""
$trigger = New-ScheduledTaskTrigger -Once -At ((Get-Date).AddMinutes(10))
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 2)
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force | Out-Null
try {
  Start-ScheduledTask -TaskName $taskName
  $deadline = (Get-Date).AddSeconds(60)
  while (-not (Test-Path -LiteralPath $done) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 300 }
  if (-not (Test-Path -LiteralPath $done)) {
    Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    "TIMEOUT" | Set-Content -LiteralPath $done -Encoding UTF8
  }
} finally {
  Unregister-ScheduledTask -TaskName $taskName -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
}
PSEOF

  scp -q "$WORK/FileIoScenarios.xlsm" "$PS_SCRIPT" "$WORK/run-inner.ps1" "$WORK/launch.ps1" "${HOST}:${udir}/"
  remote "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -ExecutionPolicy Bypass -File '${wdir}\\launch.ps1' -RunDir '${wdir}' -RepeatId '${repeat}'"
  local status
  status="$(remote "cat '$udir/done.flag' 2>/dev/null" | tr -d '\r\357\273\277')"
  if [ "$status" != "OK" ]; then
    echo "Excel File I/O capture $repeat failed ($status):" >&2
    remote "cat '$udir/run.log' 2>/dev/null || true" >&2
    exit 1
  fi
  scp -q "${HOST}:${udir}/capture.json" "$WORK/cap-${repeat}.json"
  remove_remote
}

run_one run-1
run_one run-2

python3 - "$FILEIO_BAS" "$WORK/cap-run-1.json" "$WORK/cap-run-2.json" "$OBS_OUT" <<'PY'
import hashlib, json, sys
from pathlib import Path

bas_path, c1_path, c2_path, out_path = map(Path, sys.argv[1:5])
c1 = json.loads(c1_path.read_text(encoding="utf-8-sig"))
c2 = json.loads(c2_path.read_text(encoding="utf-8-sig"))
assert c1["environment"] == c2["environment"], "environments differed"
raw1 = c1["result"]["raw_value"]
raw2 = c2["result"]["raw_value"]
assert raw1 == raw2, f"runs differed:\n{raw1}\n---\n{raw2}"

scenarios = {}
for line in raw1.replace("\r\n", "\n").splitlines():
    if not line:
        continue
    if "=" not in line:
        print(f"UNEXPECTED LINE IN RAW1: {line!r}\nFULL RAW1:\n{raw1}", file=sys.stderr)
        sys.exit(1)
    k, v = line.split("=", 1)
    scenarios[k] = v

obs = {
    "schema": 1,
    "kind": "observation",
    "case": "fileio-excel-scenarios",
    "profile": f"fileio-win64-excel-{c1['environment']['locale']}",
    "source": {
        "canonical_sha256": {
            "FileIoScenarios.bas": hashlib.sha256(bas_path.read_bytes().replace(b"\r\n", b"\n")).hexdigest()
        }
    },
    "reference": c1["environment"],
    "capture": {
        "method": "excel.com.application_run.preimported_workbook",
        "repeats_verified": 2,
        "repeat_ids": [c1["repeat_id"], c2["repeat_id"]],
        "captured_at_utc": [c1["captured_at_utc"], c2["captured_at_utc"]],
        "reviewed_origin": "tests/host/fileio",
    },
    "scenarios": scenarios,
}
out_path.parent.mkdir(parents=True, exist_ok=True)
out_path.write_text(json.dumps(obs, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
print(f"Wrote {out_path} ({len(scenarios)} byte-identical scenarios)")
for k, v in scenarios.items():
    print(f"  {k}: {v}")
PY
