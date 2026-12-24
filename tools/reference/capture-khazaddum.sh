#!/usr/bin/env bash
# Capture reviewed VBA probe observations from Microsoft Excel on a Windows reference host.
# Runs two independent Excel sessions, verifies they agree byte-for-byte, stores raw captures
# under gitignored tests/captures/, and writes a sanitized reviewed observation JSON.
set -euo pipefail

HOST="${VB_REF_HOST:-khazaddum}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
MODULE_REL="tests/probes/VbaProbes.bas"
ENTRY="VbaProbes.ProbeReport"
CASE_ID="vba-probes-composite"
PREDICTED_FILE="$REPO_ROOT/tests/probes/predicted.txt"
CAPTURES_DIR="$REPO_ROOT/tests/captures"
OBS_DIR="$REPO_ROOT/tests/probes/observations"
PS_SCRIPT="$REPO_ROOT/tools/reference/excel-probe.ps1"

cd "$REPO_ROOT"

SOURCE_REV="$(git rev-parse HEAD)"
RUNNER_REV="$(git hash-object "$PS_SCRIPT")"
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
WORK_TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-ref-capture.XXXXXX")"
trap 'rm -rf "$WORK_TMP"' EXIT

# Extract canonical reviewed bytes from Git HEAD (never arbitrary working-tree edits).
git show "HEAD:$MODULE_REL" > "$WORK_TMP/canonical.bas"
CANONICAL_SHA256="$(sha256sum "$WORK_TMP/canonical.bas" | awk '{print $1}')"

# Ensure CRLF for Office VBE File -> Import, recording whether conversion occurred.
ruby -e '
  raw = File.binread(ARGV[0])
  crlf = raw.gsub(/\r\n/, "\n").gsub(/\r/, "\n").gsub(/\n/, "\r\n")
  File.binwrite(ARGV[1], crlf)
  puts(raw == crlf ? "unchanged" : "lf_to_crlf")
' "$WORK_TMP/canonical.bas" "$WORK_TMP/VbaProbes.bas" > "$WORK_TMP/eol_mode.txt"
EOL_MODE="$(cat "$WORK_TMP/eol_mode.txt")"

mkdir -p "$CAPTURES_DIR" "$OBS_DIR"

run_one() {
  local repeat_id="$1"
  local out_local="$CAPTURES_DIR/${CASE_ID}-${STAMP}-${repeat_id}.json"
  local remote_run_id="vbref-${STAMP}-${repeat_id}-$$"

  # Stage into an isolated per-run directory on the Windows reference host via WSL interop.
  local win_base
  win_base="$(ssh -o BatchMode=yes "$HOST" '/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -Command "[Console]::Write(\$env:LOCALAPPDATA)"')"
  win_base="${win_base//$'\r'/}"
  local wsl_base
  wsl_base="$(ssh -o BatchMode=yes "$HOST" "wslpath -u '${win_base}\\visualblood-ref\\runs\\${remote_run_id}'")"
  wsl_base="${wsl_base//$'\r'/}"
  local win_run_dir="${win_base}\\visualblood-ref\\runs\\${remote_run_id}"

  ssh -o BatchMode=yes "$HOST" "mkdir -p '$wsl_base'"
  scp -q -o BatchMode=yes "$PS_SCRIPT" "$WORK_TMP/VbaProbes.bas" "${HOST}:${wsl_base}/"

  local rc=0
  timeout 90s ssh -o BatchMode=yes "$HOST" \
    "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -ExecutionPolicy Bypass -File '${win_run_dir}\\excel-probe.ps1' -ModulePath '${win_run_dir}\\VbaProbes.bas' -Entry '${ENTRY}' -OutJson '${win_run_dir}\\capture.json' -CaseId '${CASE_ID}' -RepeatId '${repeat_id}' -CanonicalSha256 '${CANONICAL_SHA256}' -SourceRevision '${SOURCE_REV}' -LineEndingConversion '${EOL_MODE}'" \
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

ruby -rjson -e '
  c1 = JSON.parse(File.read(ARGV[0]).sub(/\A\xEF\xBB\xBF/, ""))
  c2 = JSON.parse(File.read(ARGV[1]).sub(/\A\xEF\xBB\xBF/, ""))
  predicted = File.readlines(ARGV[2], chomp: true)
  obs_dir = ARGV[3]
  runner_rev = ARGV[4]

  abort("run-1 did not return") unless c1["outcome"] == "returned"
  abort("run-2 did not return") unless c2["outcome"] == "returned"
  abort("run-1 and run-2 raw_value differ!") unless c1["result"]["raw_value"] == c2["result"]["raw_value"]
  abort("run-1 and run-2 environment differ!") unless c1["environment"] == c2["environment"]

  env = c1["environment"]
  arch = env["process_arch"] == "x64" ? "win64" : "win32"
  locale = env["locale"]
  profile = "vba71-#{arch}-excel-#{locale}"
  rows = c1["result"]["rows"]

  puts "=== Verified 2 independent Excel captures agree ==="
  puts "Profile: #{profile}"
  puts "Office:  #{env["host_product"]} #{env["office_file_version"]} (Excel #{env["excel_version"]} build #{env["excel_build"]}, #{env["process_arch"]})"
  puts "VBA:     #{env["vba_engine_version"]}"
  puts "OS:      Windows #{env["os_version"]}, locale=#{locale}, ui_lcid=#{env["ui_language_lcid"]}, tz=#{env["time_zone"]}"
  puts "Rows:    #{rows.length} (ends_with_crlf=#{c1["result"]["ends_with_crlf"]})"

  mismatches = 0
  [rows.length, predicted.length].max.times do |i|
    r = rows[i]
    p_row = predicted[i]
    if r == p_row
      puts "  MATCH  [#{i + 1}] #{r}"
    else
      mismatches += 1
      puts "  DIFF   [#{i + 1}] observed=#{r.inspect} predicted=#{p_row.inspect}"
    end
  end

  obs = {
    "schema" => 1,
    "kind" => "observation",
    "case" => c1["case"],
    "entry" => c1["entry"],
    "profile" => profile,
    "outcome" => c1["outcome"],
    "source" => c1["source"],
    "reference" => {
      "host_product" => env["host_product"],
      "office_file_version" => env["office_file_version"],
      "excel_version" => env["excel_version"],
      "excel_build" => env["excel_build"],
      "process_arch" => env["process_arch"],
      "vba_engine_version" => env["vba_engine_version"],
      "os_version" => env["os_version"],
      "locale" => env["locale"],
      "ui_language_lcid" => env["ui_language_lcid"],
      "calendar" => env["calendar"],
      "time_zone" => env["time_zone"]
    },
    "capture" => {
      "method" => c1["capture_method"],
      "runner_blob_sha1" => runner_rev,
      "repeats_verified" => 2,
      "repeat_ids" => [c1["repeat_id"], c2["repeat_id"]],
      "captured_at_utc" => [c1["captured_at_utc"], c2["captured_at_utc"]],
      "reviewed_origin" => "tests/probes/VbaProbes.bas"
    },
    "result" => {
      "type" => c1["result"]["type"],
      "ends_with_crlf" => c1["result"]["ends_with_crlf"],
      "rows" => rows
    }
  }

  out_path = File.join(obs_dir, "#{profile}.json")
  File.write(out_path, JSON.pretty_generate(obs) + "\n")
  puts "Wrote sanitized observation: #{out_path} (mismatches vs predicted.txt: #{mismatches})"
' "$CAP1" "$CAP2" "$PREDICTED_FILE" "$OBS_DIR" "$RUNNER_REV"
