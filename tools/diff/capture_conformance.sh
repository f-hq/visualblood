#!/usr/bin/env bash
# Capture reviewed Microsoft Excel VBA 7.1 observations for all standalone conformance cases
# in tests/conformance/ using one batched .xlsm workbook (BatchRunner.RunAll).
# Runs two independent Excel sessions, verifies they agree byte-for-byte, saves raw captures
# under gitignored tests/captures/, compares every observed row against prediction.json, and
# writes a sanitized schema-1 observation JSON under tests/conformance/observations/.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the Windows reference SSH host alias}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
CONFORMANCE_DIR="$REPO_ROOT/tests/conformance"
CAPTURES_DIR="$REPO_ROOT/tests/captures"
OBS_DIR="$CONFORMANCE_DIR/observations"
PS_SCRIPT="$REPO_ROOT/tools/reference/excel-probe.ps1"
PACKER_SCRIPT="$REPO_ROOT/tools/reference/pack_xlsm.py"
BATCH_PACK_SCRIPT="$REPO_ROOT/tools/diff/batch_pack.py"
CASE_ID="conformance-batch"
ENTRY="BatchRunner.RunAll"

cd "$REPO_ROOT"

SOURCE_REV="$(git rev-parse HEAD)"
RUNNER_REV="$(git hash-object "$PS_SCRIPT")"
PACKER_REV="$(git hash-object "$PACKER_SCRIPT")"
BATCH_PACK_REV="$(git hash-object "$BATCH_PACK_SCRIPT")"
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
WORK_TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-conf-capture.XXXXXX")"
trap 'rm -rf "$WORK_TMP"' EXIT

# Compute a deterministic canonical SHA-256 across all conformance manifests and .bas and .cls sources.
CANONICAL_SHA256="$(python3 -c '
import hashlib, pathlib, sys
root = pathlib.Path(sys.argv[1])
h = hashlib.sha256()
for p in sorted(root.rglob("*")):
    if p.relative_to(root).parts[0] == "vbscript":
        continue
    if p.is_file() and p.name in ("manifest.toml",) or (p.is_file() and p.suffix.lower() in (".bas", ".cls")):
        rel = p.relative_to(root).as_posix()
        norm = p.read_bytes().replace(b"\r\n", b"\n").replace(b"\r", b"\n")
        file_sha = hashlib.sha256(norm).hexdigest()
        h.update(f"{rel}\0{file_sha}\n".encode("utf-8"))
print(h.hexdigest())
' "$CONFORMANCE_DIR")"

# Pack all conformance cases + BatchRunner.bas into one .xlsm workbook.
python3 "$BATCH_PACK_SCRIPT" \
  --conformance-dir "$CONFORMANCE_DIR" \
  -o "$WORK_TMP/ConformanceBatch.xlsm"

mkdir -p "$CAPTURES_DIR" "$OBS_DIR"

run_one() {
  local repeat_id="$1"
  local out_local="$CAPTURES_DIR/${CASE_ID}-${STAMP}-${repeat_id}.json"
  local remote_run_id="vbconf-${STAMP}-${repeat_id}-$$"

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
    -WorkbookPath (Join-Path $RunDir "ConformanceBatch.xlsm") `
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
$taskName = "vbconf-" + [guid]::NewGuid().ToString("N").Substring(0, 12)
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
  for ($i = 0; $i -lt 90; $i++) {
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
' "$WORK_TMP/run-config.json" "$ENTRY" "$CASE_ID" "$repeat_id" "$CANONICAL_SHA256" "$SOURCE_REV" "unchanged"

  scp -q -o BatchMode=yes \
    "$PS_SCRIPT" \
    "$WORK_TMP/ConformanceBatch.xlsm" \
    "$WORK_TMP/run-config.json" \
    "$WORK_TMP/run-inner.ps1" \
    "$WORK_TMP/launch-run.ps1" \
    "${HOST}:${wsl_base}/"

  local rc=0
  timeout 120s ssh -o BatchMode=yes "$HOST" \
    "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -ExecutionPolicy Bypass -File '${win_run_dir}\\launch-run.ps1' -RunDir '${win_run_dir}'" \
    || rc=$?

  if [ "$rc" -eq 0 ]; then
    scp -q -o BatchMode=yes "${HOST}:${wsl_base}/capture.json" "$out_local"
  fi
  ssh -o BatchMode=yes "$HOST" "rm -rf '$wsl_base'" || true

  if [ "$rc" -ne 0 ]; then
    echo "Conformance capture $repeat_id failed (exit $rc)" >&2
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
sys.path.insert(0, str(pathlib.Path(sys.argv[7]) / "tools" / "diff"))
import batch_pack
import compare

c1 = json.loads(pathlib.Path(sys.argv[1]).read_text(encoding="utf-8-sig"))
c2 = json.loads(pathlib.Path(sys.argv[2]).read_text(encoding="utf-8-sig"))
conformance_dir = pathlib.Path(sys.argv[3])
obs_dir = pathlib.Path(sys.argv[4])
runner_rev = sys.argv[5]
packer_rev = sys.argv[6]
batch_pack_rev = sys.argv[8]

if c1["outcome"] != "returned":
    sys.exit("run-1 did not return")
if c2["outcome"] != "returned":
    sys.exit("run-2 did not return")
if c1["result"]["raw_value"] != c2["result"]["raw_value"]:
    sys.exit("run-1 and run-2 raw_value differ!")
if c1["environment"] != c2["environment"]:
    sys.exit("run-1 and run-2 environment differ!")

cases = batch_pack.discover_cases(conformance_dir)
pred_by_id = {entry.case_id: entry.prediction["result"].get("value") for entry in cases}

env = c1["environment"]
arch = "win64" if env["process_arch"] == "x64" else "win32"
locale = env["locale"]
profile = f"vba71-{arch}-excel-{locale}"
rows = c1["result"]["rows"]

print("=== Verified 2 independent Excel conformance batch captures agree byte-for-byte ===")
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
print("Rows:    {} (expected {}, ends_with_crlf={})".format(len(rows), len(cases), c1["result"]["ends_with_crlf"]))

seen_ids = []
matched = 0
diffs = []
for i, row in enumerate(rows, start=1):
    if "|" not in row:
        diffs.append((f"<row {i}>", row, "<malformed: missing |>"))
        print(f"  DIFF   [{i:2d}] malformed row={row!r}")
        continue
    case_id, observed_val = row.split("|", 1)
    seen_ids.append(case_id)
    expected_val = pred_by_id.get(case_id)
    if observed_val == expected_val:
        matched += 1
        print(f"  MATCH  [{i:2d}] {row}")
    else:
        diffs.append((case_id, observed_val, expected_val))
        print(f"  DIFF   [{i:2d}] {case_id}: observed={observed_val!r} predicted={expected_val!r}")

missing = [cid for cid in pred_by_id if cid not in seen_ids]
extra = [cid for cid in seen_ids if cid not in pred_by_id]
if missing:
    print(f"  MISSING cases: {missing}")
if extra:
    print(f"  EXTRA cases:   {extra}")

# Build clean, sanitized schema-1 observation bundle (no hostname, username, or local paths).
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
        "batch_pack_blob_sha1": batch_pack_rev,
        "repeats_verified": 2,
        "repeat_ids": [c1["repeat_id"], c2["repeat_id"]],
        "captured_at_utc": [c1["captured_at_utc"], c2["captured_at_utc"]],
        "reviewed_origin": "tests/conformance",
        "case_count": len(cases),
    },
    "result": {
        "type": c1["result"]["type"],
        "ends_with_crlf": c1["result"]["ends_with_crlf"],
        "rows": rows,
    },
}

errors = compare.validate_reference_record(obs)
if errors:
    sys.exit("Generated observation failed schema validation:\n" + "\n".join(errors))

out_path = obs_dir / f"{profile}.json"
out_path.write_text(json.dumps(obs, indent=2) + "\n", encoding="utf-8")
print(f"Summary: {matched}/{len(cases)} matched predictions, {len(diffs)} diffs, {len(missing)} missing, {len(extra)} extra")
print(f"Wrote sanitized observation: {out_path}")
' "$CAP1" "$CAP2" "$CONFORMANCE_DIR" "$OBS_DIR" "$RUNNER_REV" "$PACKER_REV" "$REPO_ROOT" "$BATCH_PACK_REV"
