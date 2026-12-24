#!/usr/bin/env bash
# Capture what Microsoft VBScript prints for every script in tests/conformance/vbscript/.
#
# Runs each script twice with the Windows Script Host (cscript.exe //Nologo) on the machine
# VB_REF_HOST, in two separate rounds that must agree byte for byte. The scripts go into a
# folder of their own under LOCALAPPDATA, which is removed afterwards. No Office program
# starts, and no setting of the machine changes.
#
# Raw captures stay under the ignored tests/captures/. The observation that is written to
# tests/conformance/observations/ holds no machine name, user name or path.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the Windows reference SSH host alias}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
PROFILE="vbscript-win64-en-SG"
CAPTURES_DIR="$REPO_ROOT/tests/captures"
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
POWERSHELL="/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"
CSCRIPT="/mnt/c/Windows/System32/cscript.exe"
cd "$REPO_ROOT"

WORK_TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-script-capture.XXXXXX")"
trap 'rm -rf "$WORK_TMP"' EXIT
mkdir -p "$WORK_TMP/scripts" "$CAPTURES_DIR"

remote() {
  ssh -o BatchMode=yes "$HOST" "$@"
}

# Number the scripts, so that no name of a case reaches a command line.
python3 - "$REPO_ROOT" "$WORK_TMP/scripts" <<'PYEOF'
import pathlib, sys
root, out = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2])
sys.path.insert(0, str(root / "tools" / "diff"))
import script_corpus
for number, case in enumerate(script_corpus.discover(root / "tests" / "conformance")):
    (out / f"{number:03}.vbs").write_bytes(case.path.read_bytes())
PYEOF

WIN_BASE="$(remote "$POWERSHELL -NoProfile -Command '[Console]::Write(\$env:LOCALAPPDATA)'" | tr -d '\r')"
REMOTE_BASE="$(remote "wslpath -u '$WIN_BASE'" | tr -d '\r')/visualblood-ref"

run_round() {
  local round="$1"
  local folder="$REMOTE_BASE/vbscript-$STAMP-$round-$$"
  mkdir -p "$WORK_TMP/$round"
  remote "mkdir -p '$folder'"
  tar -C "$WORK_TMP/scripts" -cf - . | remote "tar -C '$folder' -xf -"
  # cscript.exe writes errors to its standard error, so any byte there fails the capture.
  remote "cd '$folder' && for f in [0-9]*.vbs; do
      timeout 30 $CSCRIPT //Nologo //T:20 \"\$f\" > \"\$f.out\" 2> \"\$f.err\" < /dev/null
      echo \$? > \"\$f.exit\"
    done; tar -cf - *.out *.err *.exit" | tar -C "$WORK_TMP/$round" -xf - || {
      remote "rm -r '$folder'"
      echo "Round $round failed" >&2
      exit 1
    }
  remote "rm -r '$folder'"
}

run_round run-1
run_round run-2
diff -r "$WORK_TMP/run-1" "$WORK_TMP/run-2" || { echo "The two rounds differ" >&2; exit 1; }
echo "=== Two rounds of cscript.exe agree byte for byte ==="

remote "$POWERSHELL -NoProfile -Command '
  \$sys = Join-Path \$env:WINDIR \"System32\"
  \$c = Get-Culture
  @{
    cscript = (Get-Item (Join-Path \$sys \"cscript.exe\")).VersionInfo.ProductVersion
    engine = (Get-Item (Join-Path \$sys \"vbscript.dll\")).VersionInfo.ProductVersion
    os = [Environment]::OSVersion.Version.ToString()
    arch = \$env:PROCESSOR_ARCHITECTURE
    locale = \$c.Name
    calendar = \$c.Calendar.GetType().FullName
    zone = [TimeZoneInfo]::Local.Id
  } | ConvertTo-Json'" | tr -d '\r' > "$WORK_TMP/machine.json"

python3 - "$REPO_ROOT" "$WORK_TMP" "$PROFILE" "$STAMP" "$CAPTURES_DIR/vbscript-$STAMP.json" <<'PYEOF'
import json, pathlib, subprocess, sys
root, work, profile, stamp, raw_path = pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]), sys.argv[3], sys.argv[4], pathlib.Path(sys.argv[5])
sys.path.insert(0, str(root / "tools" / "diff"))
import compare, script_corpus

corpus = root / "tests" / "conformance"
machine = json.loads((work / "machine.json").read_text(encoding="utf-8"))
if machine["arch"] != "AMD64" or machine["locale"] != profile.split("-", 2)[2]:
    sys.exit(f"the machine does not have the profile {profile}")
rows, matched = [], 0
for number, case in enumerate(script_corpus.discover(corpus)):
    base = work / "run-1" / f"{number:03}.vbs"
    code = base.with_name(base.name + ".exit").read_text().strip()
    errors = base.with_name(base.name + ".err").read_bytes()
    if code != "0" or errors:
        sys.exit(f"{case.case_id}: cscript.exe ended with {code}: {errors.decode('utf-8', 'replace')}")
    lines = script_corpus.output_lines(base.with_name(base.name + ".out").read_bytes())
    # A script that fails prints its path. None may reach the repository.
    if any("vbscript" in line.lower() and ".vbs" in line.lower() for line in lines):
        sys.exit(f"{case.case_id}: the script ended with an error: {lines[-1]}")
    matched += lines == case.prediction
    print(f"  {'MATCH' if lines == case.prediction else 'DIFF ':5}  {case.case_id}")
    rows.append({"case": case.case_id, "output": lines})

git = lambda *args: subprocess.run(["git", *args], cwd=root, check=True, capture_output=True, text=True).stdout.strip()
record = {
    "schema": 1,
    "kind": "observation",
    "case": "vbscript-corpus",
    "entry": "cscript.exe",
    "profile": profile,
    "outcome": "returned",
    "source": {"revision": git("rev-parse", "HEAD"), "canonical_sha256": script_corpus.digest(corpus)},
    "reference": {
        "host_product": "Microsoft Windows Script Host",
        "script_engine_version": f"VBScript {machine['engine']}",
        "cscript_version": machine["cscript"],
        "process_arch": "x64",
        "os_version": machine["os"],
        "locale": machine["locale"],
        "calendar": machine["calendar"],
        "time_zone": machine["zone"],
    },
    "capture": {
        "method": "cscript.exe //Nologo",
        "runner_blob_sha1": git("hash-object", "tools/reference/capture_vbscript.sh"),
        "captured_at_utc": f"{stamp[:4]}-{stamp[4:6]}-{stamp[6:8]}T{stamp[9:11]}:{stamp[11:13]}:{stamp[13:15]}Z",
        "repeat_ids": ["run-1", "run-2"],
        "reviewed_origin": "tests/conformance/vbscript",
    },
    "result": {"type": "Output", "rows": rows},
}
problems = compare.validate_reference_record(record)
if problems:
    sys.exit("; ".join(problems))
text = json.dumps(record, indent=2) + "\n"
raw_path.write_text(text, encoding="utf-8")
(corpus / "observations" / f"{profile}.json").write_text(text, encoding="utf-8")
print(f"Summary: {matched}/{len(rows)} matched predictions")
PYEOF
echo "Wrote tests/conformance/observations/$PROFILE.json"
