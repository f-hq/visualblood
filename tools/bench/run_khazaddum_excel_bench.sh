#!/usr/bin/env bash
# Measure Microsoft Excel VBA 7.1 on a Windows reference host reached over SSH (WSL shell).
#
# Usage: VB_REF_HOST=<ssh-alias> tools/bench/run_khazaddum_excel_bench.sh
#
# Warm samples of the fib_recursive batch are timed inside VBA with QueryPerformanceCounter.
# Launch samples time a fresh Excel process from creation until hello.bas has returned.
# The raw capture with its summary goes to the gitignored tests/captures/ directory.
set -euo pipefail

HOST="${VB_REF_HOST:?Set VB_REF_HOST to the SSH alias of the Windows reference host}"
REPO_ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
cd "$REPO_ROOT"

CASE_DIR="bench/cases/fib_recursive"
HELLO="tests/examples/hello.bas"
POWERSHELL=/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe
STAMP="$(date -u +%Y%m%dT%H%M%SZ)"
RUN_ID="vbbench-${STAMP}-$$"
OUT="tests/captures/excel-bench-${STAMP}.json"
WORK="$(mktemp -d "${TMPDIR:-/tmp}/vb-excel-bench.XXXXXX")"
REMOTE_DIR=""

remote() { ssh -o BatchMode=yes -o ConnectTimeout=15 "$HOST" "$@"; }

cleanup() {
  rm -rf "$WORK"
  if [ -n "$REMOTE_DIR" ]; then
    remote "rm -rf '$REMOTE_DIR'" || echo "Could not remove the remote run directory $RUN_ID" >&2
  fi
}
trap cleanup EXIT

cat > "$WORK/BenchTimer.bas" <<'VBA'
Attribute VB_Name = "BenchTimer"
Option Explicit

Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef ticks As LongLong) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As LongLong) As Long

Private Function EmptyBatch(ByVal n As Long, ByVal rounds As Long) As Long
End Function

' Rows: freq|hz, parity|type|value, empty|i|start|stop, warmup|i|type|value,
' sample|i|start|stop|type|value. Text is built outside every timed interval.
Public Function RunBench(ByVal n As Long, ByVal rounds As Long, ByVal warmups As Long, ByVal samples As Long) As String
    Dim report As String
    Dim t0 As LongLong
    Dim t1 As LongLong
    Dim value As Long
    Dim i As Long

    If QueryPerformanceFrequency(t0) = 0 Then Err.Raise 5, , "QueryPerformanceFrequency failed"
    report = "freq|" & CStr(t0)
    report = report & vbLf & "parity|" & TypeName(Batch(n, rounds)) & "|" & CStr(Batch(n, rounds))

    For i = 1 To 100
        QueryPerformanceCounter t0
        value = EmptyBatch(n, rounds)
        QueryPerformanceCounter t1
        report = report & vbLf & "empty|" & i & "|" & CStr(t0) & "|" & CStr(t1)
    Next i

    For i = 1 To warmups
        value = Batch(n, rounds)
        report = report & vbLf & "warmup|" & i & "|" & TypeName(value) & "|" & CStr(value)
    Next i

    For i = 1 To samples
        value = 0
        QueryPerformanceCounter t0
        value = Batch(n, rounds)
        QueryPerformanceCounter t1
        report = report & vbLf & "sample|" & i & "|" & CStr(t0) & "|" & CStr(t1) & "|" & TypeName(value) & "|" & CStr(value)
    Next i
    RunBench = report
End Function
VBA

# Debug.Print output is not readable from outside, so the wrapper reports that Main returned.
cat > "$WORK/HelloProbe.bas" <<'VBA'
Attribute VB_Name = "HelloProbe"
Option Explicit

Public Function RunHello() As String
    Main
    RunHello = "main-returned"
End Function
VBA

# Benchmark the committed source, never working-tree edits. The only change is the
# VB_Name header that Office stores with every module.
stage_module() {
  git show "HEAD:$1" > "$WORK/canonical"
  { printf 'Attribute VB_Name = "%s"\n' "$2"; cat "$WORK/canonical"; } > "$WORK/$2.bas"
  sha256sum "$WORK/canonical" | cut -d' ' -f1
}
FIB_SHA="$(stage_module "$CASE_DIR/fib_batch.bas" fib_batch)"
HELLO_SHA="$(stage_module "$HELLO" hello)"

python3 tools/reference/pack_xlsm.py -o "$WORK/fib_batch.xlsm" "$WORK/fib_batch.bas" "$WORK/BenchTimer.bas"
python3 tools/reference/pack_xlsm.py -o "$WORK/hello.xlsm" "$WORK/hello.bas" "$WORK/HelloProbe.bas"

python3 - "$CASE_DIR/manifest.json" "$WORK" "$FIB_SHA" "$HELLO_SHA" "$(git rev-parse HEAD)" <<'PY'
import hashlib, json, pathlib, sys
manifest, work = json.loads(pathlib.Path(sys.argv[1]).read_text()), pathlib.Path(sys.argv[2])
sha = lambda name: hashlib.sha256((work / name).read_bytes()).hexdigest()
config = {
    "case": manifest["id"], "n": manifest["n"], "rounds": manifest["rounds"],
    "expected_type": manifest["expected_type"], "expected_checksum": manifest["expected_checksum"],
    "warmups": 5, "samples": 20, "launches": 5,
    "source_revision": sys.argv[5],
    "canonical_sha256": {"fib_batch.bas": sys.argv[3], "hello.bas": sys.argv[4]},
    "staged_sha256": {n: sha(n) for n in (
        "fib_batch.bas", "BenchTimer.bas", "fib_batch.xlsm", "hello.bas", "HelloProbe.bas", "hello.xlsm")},
}
(work / "run-config.json").write_text(json.dumps(config, indent=2) + "\n")
PY

WIN_BASE="$(remote "$POWERSHELL -NoProfile -Command '[Console]::Write(\$env:LOCALAPPDATA)'" | tr -d '\r')"
[ -n "$WIN_BASE" ] || { echo "Could not read LOCALAPPDATA on the reference host" >&2; exit 1; }
WIN_DIR="${WIN_BASE}\\visualblood-ref\\trusted\\${RUN_ID}"
TARGET_DIR="$(remote "wslpath -u '$WIN_DIR'" | tr -d '\r')"
case "$TARGET_DIR" in
  */visualblood-ref/trusted/"$RUN_ID") REMOTE_DIR="$TARGET_DIR" ;;
  *) echo "Unexpected remote run directory" >&2; exit 1 ;;
esac
remote "mkdir -p '$REMOTE_DIR'"
scp -q -o BatchMode=yes tools/bench/excel_bench.ps1 "$WORK/fib_batch.xlsm" "$WORK/hello.xlsm" \
  "$WORK/run-config.json" "$HOST:$REMOTE_DIR/"

rc=0
timeout 200s ssh -o BatchMode=yes "$HOST" \
  "$POWERSHELL -NoProfile -ExecutionPolicy Bypass -File '${WIN_DIR}\\excel_bench.ps1' -RunDir '$WIN_DIR' -Launch" || rc=$?
[ "$rc" -eq 0 ] || { echo "Excel benchmark failed (exit $rc)" >&2; exit "$rc"; }
scp -q -o BatchMode=yes "$HOST:$REMOTE_DIR/capture.json" "$WORK/capture.json"

mkdir -p tests/captures
PYTHONDONTWRITEBYTECODE=1 PYTHONPATH=tools/bench python3 - "$WORK/capture.json" "$OUT" <<'PY'
import json, pathlib, sys
from bench_runner import percentile, summarize_durations

capture = json.loads(pathlib.Path(sys.argv[1]).read_text(encoding="utf-8-sig"))
config = capture["config"]
expected = [config["expected_type"], str(config["expected_checksum"])]
rows = {}
for line in capture["warm"]["value"].split("\n"):
    kind, *fields = line.split("|")
    rows.setdefault(kind, []).append(fields)

errors = []
freq = int(rows["freq"][0][0])
for kind, count in (("parity", 1), ("empty", 100), ("warmup", config["warmups"]), ("sample", config["samples"])):
    if len(rows.get(kind, [])) != count:
        errors.append(f"expected {count} {kind} rows, got {len(rows.get(kind, []))}")
for kind in ("parity", "warmup", "sample"):
    errors += [f"{kind} {r} is not {expected}" for r in rows.get(kind, []) if r[-2:] != expected]
errors += [f"launch {i} did not finish hello.bas" for i, run in enumerate(capture["launches"], 1)
           if run["value"] != "main-returned"]
if len(capture["launches"]) != config["launches"]:
    errors.append("missing launch samples")

to_ns = lambda r: (int(r[2]) - int(r[1])) * 1_000_000_000 // freq
if any(int(r[2]) <= int(r[1]) for r in rows.get("sample", [])):
    errors.append("a sample has a non-positive duration")
capture["errors"] = errors
capture["summary"] = None
if not errors:
    def spread(values):
        values = sorted(float(v) for v in values)
        return {"median": percentile(values, 50), "q1": percentile(values, 25), "q3": percentile(values, 75),
                "min": values[0], "max": values[-1]}
    launches = capture["launches"]
    capture["summary"] = {
        "timer_frequency_hz": freq,
        "warm_batch": summarize_durations([to_ns(r) for r in rows["sample"]], config["rounds"]),
        "empty_wrapper_ns": spread(to_ns(r) for r in rows["empty"]),
        "launch_to_hello_ms": spread(run["returned_ms"] for run in launches),
        "launch_peak_working_set_bytes": spread(run["peak_working_set_bytes"] for run in launches),
        "launch_note": "Fresh Excel process per sample, created through COM, no reboot or file-cache flush.",
    }
pathlib.Path(sys.argv[2]).write_text(json.dumps(capture, indent=2) + "\n", encoding="utf-8")
print(f"Saved raw capture: {sys.argv[2]}")
if errors:
    sys.exit("INVALID: " + "; ".join(errors))

s = capture["summary"]; w = s["warm_batch"]; e = s["empty_wrapper_ns"]
l = s["launch_to_hello_ms"]; m = s["launch_peak_working_set_bytes"]
print(f"Excel {capture['warm']['excel_file_version']}, VBE7 {capture['warm']['vbe7_file_version']}")
print(f"Checksum: {expected[0]} {expected[1]} on parity check, {config['warmups']} warmups and {config['samples']} samples")
print(f"Batch({config['n']}, {config['rounds']}): median {w['median_ms']:.2f} ms, IQR {w['iqr_ns'] / 1e6:.2f} ms, "
      f"range {w['min_ns'] / 1e6:.2f} to {w['max_ns'] / 1e6:.2f} ms")
print(f"Per round: median {w['median_per_round_ns'] / 1e6:.4f} ms, IQR {w['iqr_per_round_ns'] / 1e6:.4f} ms")
print(f"Timer: {freq} Hz, empty wrapper median {e['median']:.0f} ns, max {e['max']:.0f} ns")
print(f"Launch to hello.bas returned: median {l['median']:.0f} ms, range {l['min']:.0f} to {l['max']:.0f} ms")
print(f"Peak working set: median {m['median'] / 2**20:.1f} MiB, max {m['max'] / 2**20:.1f} MiB")
PY
