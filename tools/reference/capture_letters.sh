#!/usr/bin/env bash
# Record which characters UCase and LCase change, for all of the first Unicode plane.
#
# Runs tests/fixtures/letters/LetterPairs.bas in Excel and LetterPairs.vbs with cscript.exe
# on the machine VB_REF_HOST, twice each. The two rounds must agree byte for byte, and so
# must the two products. Excel opens its workbook from the scoped Trusted Location of the
# other captures, in a one-shot task of the signed-in user. No setting changes, and the
# folder and the task of each round are removed afterwards.
#
# Writes tests/fixtures/letters/pairs.json, which holds no machine name, user name or path.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the Windows reference SSH host alias}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
FIXTURE="$REPO_ROOT/tests/fixtures/letters"
POWERSHELL="/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"
CSCRIPT="/mnt/c/Windows/System32/cscript.exe"
cd "$REPO_ROOT"

WORK_TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-letters.XXXXXX")"
trap 'rm -rf "$WORK_TMP"' EXIT

remote() {
  ssh -o BatchMode=yes "$HOST" "$@"
}

python3 tools/reference/pack_xlsm.py -o "$WORK_TMP/LetterPairs.xlsm" "$FIXTURE/LetterPairs.bas" > /dev/null
cp "$FIXTURE/LetterPairs.vbs" tools/reference/excel-probe.ps1 "$WORK_TMP/"

cat > "$WORK_TMP/inner.ps1" <<'PSEOF'
param([string]$RunDir)
try {
  & (Join-Path $RunDir "excel-probe.ps1") -WorkbookPath (Join-Path $RunDir "LetterPairs.xlsm") `
    -Entry "LetterPairs.Report" -OutJson (Join-Path $RunDir "excel.json") -CaseId "letter-pairs" `
    -RepeatId "letters" -CanonicalSha256 "none" -SourceRevision "none" *> (Join-Path $RunDir "run.log")
} finally {
  "done" | Set-Content -LiteralPath (Join-Path $RunDir "done.flag")
}
PSEOF

cat > "$WORK_TMP/launch.ps1" <<'PSEOF'
param([string]$RunDir)
$ErrorActionPreference = 'Stop'
$name = "vbletters-" + [guid]::NewGuid().ToString("N").Substring(0, 12)
$action = New-ScheduledTaskAction -Execute "powershell.exe" `
  -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$RunDir\inner.ps1`" -RunDir `"$RunDir`""
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName $name -Action $action -Principal $principal | Out-Null
try {
  Start-ScheduledTask -TaskName $name
  for ($i = 0; $i -lt 90 -and -not (Test-Path -LiteralPath "$RunDir\done.flag"); $i++) { Start-Sleep -Seconds 1 }
} finally {
  Unregister-ScheduledTask -TaskName $name -Confirm:$false
}
PSEOF

WIN_BASE="$(remote "$POWERSHELL -NoProfile -Command '[Console]::Write(\$env:LOCALAPPDATA)'" | tr -d '\r')"

run_round() {
  local win_folder="$WIN_BASE\\visualblood-ref\\trusted\\letters-$(date -u +%Y%m%dT%H%M%SZ)-$1-$$"
  local folder ok=0
  folder="$(remote "wslpath -u '$win_folder'" | tr -d '\r')"
  mkdir -p "$WORK_TMP/$1"
  remote "mkdir -p '$folder'"
  scp -q -o BatchMode=yes "$WORK_TMP"/*.ps1 "$WORK_TMP"/LetterPairs.* "$HOST:$folder/" &&
    timeout 120 ssh -o BatchMode=yes "$HOST" \
      "$POWERSHELL -NoProfile -ExecutionPolicy Bypass -File '$win_folder\\launch.ps1' -RunDir '$win_folder'" &&
    remote "cd '$folder' && timeout 60 $CSCRIPT //Nologo LetterPairs.vbs < /dev/null" > "$WORK_TMP/$1/vbscript.txt" &&
    scp -q -o BatchMode=yes "$HOST:$folder/excel.json" "$WORK_TMP/$1/" && ok=1
  remote "rm -r '$folder'"
  [ "$ok" -eq 1 ] || { echo "Round $1 failed" >&2; exit 1; }
}

run_round run-1
run_round run-2
ENGINE="$(remote "$POWERSHELL -NoProfile -Command '(Get-Item (Join-Path \$env:WINDIR \"System32\\vbscript.dll\")).VersionInfo.ProductVersion'" | tr -d '\r')"

python3 - "$WORK_TMP" "$FIXTURE" "$ENGINE" <<'PYEOF'
import hashlib, json, pathlib, sys
work, fixture, engine = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]), sys.argv[3]
results = []
for name in ("run-1", "run-2"):
    capture = json.loads((work / name / "excel.json").read_text(encoding="utf-8-sig"))
    if capture["outcome"] != "returned":
        sys.exit(f"Excel failed: {capture['error_message']}")
    environment = capture["environment"]
    results.append(capture["result"]["rows"])
    results.append((work / name / "vbscript.txt").read_text(encoding="ascii").splitlines())
if any(rows != results[0] for rows in results) or [r.split()[0] for r in results[0]] != ["upper", "lower"]:
    sys.exit("the rounds or the two products differ")
record = {
    "schema": 1,
    "kind": "observation",
    "case": "letter-pairs",
    "sources": {n: hashlib.sha256((fixture / n).read_bytes().replace(b"\r\n", b"\n")).hexdigest()
                for n in ("LetterPairs.bas", "LetterPairs.vbs")},
    "reference": {
        "excel_build": environment["excel_build"],
        "vba_engine_version": environment["vba_engine_version"],
        "script_engine_version": f"VBScript {engine}",
        "process_arch": environment["process_arch"],
        "os_version": environment["os_version"],
        "locale": environment["locale"],
    },
}
for row in results[0]:
    kind, *pairs = row.split()
    record[kind] = [" ".join(pairs[i : i + 10]) for i in range(0, len(pairs), 10)]
(fixture / "pairs.json").write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
print(f"Excel and VBScript agree in two rounds: {len(results[0][0].split()) - 1} letters change to upper case")
PYEOF
