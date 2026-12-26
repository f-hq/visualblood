#!/usr/bin/env python3
"""Collect aggregate compatibility and speed metrics for Visual Blood's private coverage page.

Usage:
    F_DATASET_URL=... F_DATASET_TOKEN=... python3 tools/coverage/collect.py \
        --out target/coverage [--store target/coverage/history.json] \
        [--include-validation] [--datasets f-office-docm,f-office-xlsm,f-office-vba-source]

Privacy rules:
- coverage.json and index.html contain aggregate counts and sanitized symptom counts only.
- No document ID, filename, path, URL, or credential is ever written to output files.
- Validation (and optional holdout) measurements store aggregate pass/total counts only.
"""

from __future__ import annotations

import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parents[1]
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from render import render_html  # noqa: E402

SCHEMA_VERSION = 1
DEFAULT_DATASETS = ("f-office-docm", "f-office-xlsm", "f-office-vba-source")
DEFAULT_CLI = Path(os.environ.get("F_DATASET_CLI", str(REPO_ROOT.parent / "f-dataset" / "dist" / "cli" / "main.js")))
IGNORE_SUFFIXES = {".json", ".txt", ".md"}

OS_IO_MARKERS = (
    "statement 'open'",
    "statement 'name'",
    "statement 'close'",
    "statement 'print #'",
    "statement 'write #'",
    "statement 'input #'",
    "statement 'line input'",
    "statement 'put'",
    "statement 'get'",
    "library name 'dir'",
    "library name 'shell'",
    "library name 'getobject'",
    "library name 'chdir'",
    "library name 'chdrive'",
    "library name 'getattr'",
    "library name 'setattr'",
    "library name 'environ'",
    "library name 'appactivate'",
    "library name 'sendkeys'",
    "library name 'macscript'",
    "library name 'kill'",
    "library name 'mkdir'",
    "library name 'rmdir'",
    "library name 'filecopy'",
    "library name 'curdir'",
)

PROTECTED_OR_EMPTY_MARKERS = (
    "protected with a password",
    "locked for viewing",
    "protectedproject",
    "file has no standard module",
    "damaged vba project",
    "ovbaerror",
    "cfberror",
    "ziperror",
    "timeout after ",
)

_URL_RE = re.compile(r"https?://\S+", re.IGNORECASE)
_UNIX_PATH_RE = re.compile(r"/(?:tmp|home|Users|var|mnt|opt|srv|root)(?:/[^\s:!,'\"]+)+")
_WIN_PATH_RE = re.compile(r"[A-Za-z]:\\(?:[^\s:!,'\"]+\\)*[^\s:!,'\"]*")
_HEX_ID_RE = re.compile(r"\b[0-9a-f]{16,}\b", re.IGNORECASE)
_PREFIX_LOC_RE = re.compile(r"^[^:]+:\d+:\d+:\s*")
_VB_PREFIX_RE = re.compile(r"^vb:\s*[^:]+:\s*")
_FILE_REF_RE = re.compile(r"\b[\w-]+\.(?:docm|dotm|xlsm|xlsb|xltm|xls|doc|bas|cls|frm|vbs)\b", re.IGNORECASE)


def sanitize_blocker(stderr: str) -> str:
    """Reduce stderr to one aggregate symptom with no paths, filenames, hashes, or URLs."""
    lines = [line.strip() for line in stderr.splitlines() if line.strip()]
    if not lines:
        return "(no stderr)"
    chosen = next((line for line in lines if "warning:" not in line.lower()), lines[0])
    chosen = _PREFIX_LOC_RE.sub("", chosen)
    chosen = _VB_PREFIX_RE.sub("", chosen)
    chosen = _URL_RE.sub("<url>", chosen)
    chosen = _UNIX_PATH_RE.sub("<path>", chosen)
    chosen = _WIN_PATH_RE.sub("<path>", chosen)
    chosen = _FILE_REF_RE.sub("<file>", chosen)
    chosen = _HEX_ID_RE.sub("<id>", chosen)
    if "blood trap: bounds_check" in chosen:
        chosen = re.sub(r"index \d+ out of bounds for len \d+", "index out of bounds", chosen)
    return " ".join(chosen.split())[:120]


def classify_blocker(message: str) -> str:
    """Bucket one sanitized blocker message into one of three honest categories."""
    low = message.lower()
    if any(marker in low for marker in PROTECTED_OR_EMPTY_MARKERS):
        return "protected_or_empty_or_damaged"
    if any(marker in low for marker in OS_IO_MARKERS):
        return "sandbox_os_io"
    return "fixable_vba_or_host"


def _run_vb(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
    try:
        proc = subprocess.run(
            [str(vb), *args, str(path)],
            capture_output=True,
            text=True,
            timeout=timeout,
            errors="replace",
            check=False,
        )
        return proc.returncode, proc.stderr
    except subprocess.TimeoutExpired:
        return 124, f"timeout after {timeout}s"


def _collect_files(split_dir: Path) -> list[Path]:
    return sorted(
        path
        for path in split_dir.iterdir()
        if path.is_file() and path.suffix.lower() not in IGNORE_SUFFIXES
    )


def _pull_split(cli_path: Path, dataset: str, split: str, dest: Path) -> Path:
    if not os.environ.get("F_DATASET_URL") or not os.environ.get("F_DATASET_TOKEN"):
        raise RuntimeError("Set F_DATASET_URL and F_DATASET_TOKEN in the environment")
    if not cli_path.is_file():
        raise FileNotFoundError(f"f-dataset CLI not found: {cli_path}")
    last_err: subprocess.CalledProcessError | None = None
    for attempt in range(3):
        concurrency = "3" if attempt == 0 else "2"
        try:
            subprocess.run(
                [
                    "node",
                    str(cli_path),
                    "pull",
                    "--concurrency",
                    concurrency,
                    "--tag",
                    f"split:{split}",
                    dataset,
                    str(dest),
                ],
                check=True,
                stdout=subprocess.DEVNULL,
            )
            last_err = None
            break
        except subprocess.CalledProcessError as exc:
            last_err = exc
    if last_err is not None:
        raise last_err
    split_dir = dest / split
    if not split_dir.is_dir():
        raise FileNotFoundError(f"Expected split directory missing: {split_dir}")
    return split_dir


def measure_office_split(
    vb: Path,
    split_dir: Path,
    host: str,
    jobs: int,
    timeout: int,
    record_blockers: bool,
    top_n: int = 15,
) -> dict:
    """Measure inspect, standalone check, and host check for an Office split."""
    files = _collect_files(split_dir)
    with ThreadPoolExecutor(jobs) as pool:
        ins_res = list(pool.map(lambda p: _run_vb(vb, ["inspect"], p, timeout), files))
        chk_res = list(pool.map(lambda p: _run_vb(vb, ["check"], p, timeout), files))
        host_res = list(pool.map(lambda p: _run_vb(vb, ["check", "--host", host], p, timeout), files))

    protected = 0
    damaged = 0
    ins_ok = 0
    for rc, err in ins_res:
        if rc == 0:
            ins_ok += 1
        else:
            low = err.lower()
            if "protected with a password" in low or "locked for viewing" in low or "protectedproject" in low:
                protected += 1
            else:
                damaged += 1

    unlocked = len(files) - protected
    check_pass = sum(1 for rc, _ in chk_res if rc == 0)
    check_host_pass = sum(1 for rc, _ in host_res if rc == 0)
    no_std_module = sum(
        1 for rc, err in host_res if rc != 0 and "file has no standard module" in err.lower()
    )
    unlocked_non_empty = max(0, unlocked - no_std_module)

    if not record_blockers:
        # Strict privacy rule for validation and holdout splits: aggregate counts only.
        return {
            "total": len(files),
            "inspect_ok": ins_ok,
            "protected": protected,
            "damaged": damaged,
            "unlocked": unlocked,
            "pass_count": check_host_pass,
            "check_standalone_pass": check_pass,
            "check_host_pass": check_host_pass,
            "unlocked_non_empty": unlocked_non_empty,
        }

    buckets: Counter[str] = Counter()
    blocker_counts: Counter[str] = Counter()
    for rc, err in host_res:
        if rc == 0:
            continue
        msg = sanitize_blocker(err)
        blocker_counts[msg] += 1
        buckets[classify_blocker(msg)] += 1

    for bucket_name in ("protected_or_empty_or_damaged", "sandbox_os_io", "fixable_vba_or_host"):
        buckets.setdefault(bucket_name, 0)

    top_blockers = [
        {"message": msg, "count": count, "bucket": classify_blocker(msg)}
        for msg, count in sorted(blocker_counts.items(), key=lambda kv: (-kv[1], kv[0]))[:top_n]
    ]
    return {
        "total": len(files),
        "inspect_ok": ins_ok,
        "protected": protected,
        "damaged": damaged,
        "unlocked": unlocked,
        "pass_count": check_host_pass,
        "check_standalone_pass": check_pass,
        "check_host_pass": check_host_pass,
        "unlocked_non_empty": unlocked_non_empty,
        "buckets": dict(sorted(buckets.items(), key=lambda kv: (-kv[1], kv[0]))),
        "top_blockers": top_blockers,
    }


def measure_source_split(
    vb: Path,
    split_dir: Path,
    jobs: int,
    timeout: int,
    record_blockers: bool,
    top_n: int = 10,
) -> dict:
    files = _collect_files(split_dir)
    with ThreadPoolExecutor(jobs) as pool:
        chk_res = list(pool.map(lambda p: _run_vb(vb, ["check"], p, timeout), files))
    passed = sum(1 for rc, _ in chk_res if rc == 0)
    if not record_blockers:
        return {"total": len(files), "pass_count": passed, "check_pass": passed}
    counts: Counter[str] = Counter(sanitize_blocker(err) for rc, err in chk_res if rc != 0)
    top_blockers = [
        {"message": msg, "count": count, "bucket": classify_blocker(msg)}
        for msg, count in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[:top_n]
    ]
    return {
        "total": len(files),
        "pass_count": passed,
        "check_pass": passed,
        "top_blockers": top_blockers,
    }


def read_conformance(repo_root: Path) -> dict:
    excel_obs = repo_root / "tests" / "conformance" / "observations" / "vba71-win64-excel-en-SG.json"
    vbs_obs = repo_root / "tests" / "conformance" / "observations" / "vbscript-win64-en-SG.json"
    probes_obs = repo_root / "tests" / "probes" / "observations" / "vba71-win64-excel-en-SG.json"
    known_diff_path = repo_root / "tests" / "conformance" / "known-differences.json"

    def _row_count(path: Path) -> int:
        if not path.is_file():
            return 0
        payload = json.loads(path.read_text(encoding="utf-8"))
        rows = payload.get("result", {}).get("rows", [])
        return len(rows) if isinstance(rows, list) else 0

    excel_total = _row_count(excel_obs)
    vbs_total = _row_count(vbs_obs)
    probes_total = _row_count(probes_obs)
    known_diffs = 0
    if known_diff_path.is_file():
        kd = json.loads(known_diff_path.read_text(encoding="utf-8"))
        known_diffs = len(kd) if isinstance(kd, (dict, list)) else 0

    return {
        "excel_vba71": {"pass_count": max(0, excel_total - known_diffs), "total": excel_total},
        "vbscript": {"pass_count": vbs_total, "total": vbs_total},
        "probes": {"pass_count": probes_total, "total": probes_total},
        "known_differences": known_diffs,
    }


def read_benchmarks(repo_root: Path) -> list[dict]:
    """Read the Windows 11 three-way Excel vs VM vs Native table from docs/PERFORMANCE.md."""
    perf_path = repo_root / "docs" / "PERFORMANCE.md"
    if not perf_path.is_file():
        return []
    text = perf_path.read_text(encoding="utf-8")
    rows: list[dict] = []

    in_main_table = False
    for line in text.splitlines():
        if line.startswith("| Program | Excel, in VBA |"):
            in_main_table = True
            continue
        if in_main_table:
            if not line.startswith("|"):
                break
            if line.startswith("|---"):
                continue
            cols = [c.strip() for c in line.strip("|").split("|")]
            if len(cols) >= 6:
                excel_ms = cols[1].split("(")[0].strip()
                vm_ratio = cols[4].split("(")[0].strip()
                native_ratio = cols[5].split("(")[0].strip()
                name = cols[0].replace("`", "")
                rows.append({
                    "name": name,
                    "excel_ms": excel_ms,
                    "vm_speedup": f"{vm_ratio}x",
                    "native_speedup": f"{native_ratio}x",
                })

    cold_match = re.search(
        r"^\|\s*hello\.bas\s*\|\s*([0-9.]+\s*ms)[^|]*\|\s*([0-9.]+\s*ms)[^|]*\|\s*([0-9.]+\s*ms)[^|]*\|\s*([0-9.]+)",
        text,
        re.MULTILINE,
    )
    if cold_match:
        excel_ms = float(cold_match.group(1).split()[0])
        vm_ms = float(cold_match.group(2).split()[0])
        native_ratio = cold_match.group(4)
        rows.append({
            "name": "Cold start (hello.bas)",
            "excel_ms": cold_match.group(1),
            "vm_speedup": f"{(excel_ms / vm_ms):.2f}x",
            "native_speedup": f"{native_ratio}x",
        })
    return rows


def git_meta(repo_root: Path) -> dict:
    def _git(*args: str) -> str:
        proc = subprocess.run(
            ["git", *args],
            cwd=repo_root,
            capture_output=True,
            text=True,
            check=False,
        )
        return proc.stdout.strip() if proc.returncode == 0 else ""

    return {
        "commit": _git("rev-parse", "--short", "HEAD") or "unknown",
        "date": _git("show", "-s", "--format=%cs", "HEAD") or "unknown",
        "subject": _git("show", "-s", "--format=%s", "HEAD") or "",
    }


def update_history(history_path: Path | None, entry: dict) -> list[dict]:
    """Append or replace by commit SHA, returning entries sorted oldest -> newest."""
    items: list[dict] = []
    if history_path and history_path.is_file():
        loaded = json.loads(history_path.read_text(encoding="utf-8"))
        if isinstance(loaded, list):
            items = loaded

    by_commit: dict[str, dict] = {}
    for item in items:
        cid = str(item.get("commit") or "")
        if cid:
            by_commit[cid] = item
    by_commit[str(entry["commit"])] = entry

    ordered = sorted(
        by_commit.values(),
        key=lambda item: (str(item.get("date") or ""), str(item.get("commit") or "")),
    )
    if history_path:
        history_path.parent.mkdir(parents=True, exist_ok=True)
        history_path.write_text(json.dumps(ordered, indent=2) + "\n", encoding="utf-8")
    return ordered


def build_vb(repo_root: Path, out_bin: Path) -> Path:
    subprocess.run(
        ["blood", "build", "apps/cli", "--opt", "3", "--lto", "thin", "-o", str(out_bin)],
        cwd=repo_root,
        check=True,
    )
    return out_bin


def build_history_entry(meta: dict, datasets: dict, conformance: dict) -> dict:
    docm_v = (datasets.get("f-office-docm") or {}).get("visible") or {}
    xlsm_v = (datasets.get("f-office-xlsm") or {}).get("visible") or {}
    src_v = (datasets.get("f-office-vba-source") or {}).get("visible") or {}
    return {
        "commit": meta["commit"],
        "date": meta["date"],
        "measured_at": meta.get("measured_at", meta["date"]),
        "subject": meta["subject"],
        "docm_pass": int(docm_v.get("check_host_pass", 0)),
        "docm_total": int(docm_v.get("total", 0)),
        "docm_unlocked": int(docm_v.get("unlocked", 0)),
        "docm_readable": int(docm_v.get("unlocked_non_empty", docm_v.get("unlocked", 0))),
        "docm_inspect_ok": int(docm_v.get("inspect_ok", 0)),
        "xlsm_pass": int(xlsm_v.get("check_host_pass", 0)),
        "xlsm_total": int(xlsm_v.get("total", 0)),
        "xlsm_unlocked": int(xlsm_v.get("unlocked", 0)),
        "xlsm_readable": int(xlsm_v.get("unlocked_non_empty", xlsm_v.get("unlocked", 0))),
        "vba_source_pass": int(src_v.get("check_pass", 0)),
        "vba_source_total": int(src_v.get("total", 0)),
        "excel_conformance": int((conformance.get("excel_vba71") or {}).get("pass_count", 0)),
        "vbscript_conformance": int((conformance.get("vbscript") or {}).get("pass_count", 0)),
        "probes_conformance": int((conformance.get("probes") or {}).get("pass_count", 0)),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--out", type=Path, required=True, help="Output directory for coverage.json and index.html")
    parser.add_argument("--store", type=Path, default=None, help="Durable history.json path")
    parser.add_argument("--vb", type=Path, default=None, help="Path to existing vb binary")
    parser.add_argument(
        "--datasets",
        default=",".join(DEFAULT_DATASETS),
        help="Comma-separated dataset names",
    )
    parser.add_argument("--include-validation", action="store_true", help="Measure aggregate-only validation counts")
    parser.add_argument("--include-holdout", action="store_true", help="Measure aggregate-only holdout counts (off by default)")
    parser.add_argument("--jobs", type=int, default=8, help="Parallel worker count")
    parser.add_argument("--timeout", type=int, default=30, help="Per-file timeout in seconds")
    parser.add_argument("--cli", type=Path, default=DEFAULT_CLI, help="Path to f-dataset CLI main.js")
    args = parser.parse_args(argv)

    datasets_list = [d.strip() for d in args.datasets.split(",") if d.strip()]
    store_path = args.store or (args.out / "history.json")
    datasets_out: dict[str, dict] = {}

    with tempfile.TemporaryDirectory(prefix="vb-coverage-") as tmp:
        tmp_root = Path(tmp)
        vb_path = args.vb or build_vb(REPO_ROOT, tmp_root / "vb")

        for ds in datasets_list:
            ds_entry: dict[str, dict] = {}
            vis_dir = _pull_split(args.cli, ds, "visible", tmp_root / ds)
            if ds == "f-office-docm":
                ds_entry["visible"] = measure_office_split(vb_path, vis_dir, "word", args.jobs, args.timeout, True)
            elif ds == "f-office-xlsm":
                ds_entry["visible"] = measure_office_split(vb_path, vis_dir, "excel", args.jobs, args.timeout, True)
            else:
                ds_entry["visible"] = measure_source_split(vb_path, vis_dir, args.jobs, args.timeout, True)

            for extra_split, enabled in (
                ("validation", args.include_validation),
                ("holdout", args.include_holdout),
            ):
                if not enabled:
                    continue
                extra_dir = _pull_split(args.cli, ds, extra_split, tmp_root / f"{ds}-{extra_split}")
                if ds == "f-office-docm":
                    ds_entry[extra_split] = measure_office_split(vb_path, extra_dir, "word", args.jobs, args.timeout, False)
                elif ds == "f-office-xlsm":
                    ds_entry[extra_split] = measure_office_split(vb_path, extra_dir, "excel", args.jobs, args.timeout, False)
                else:
                    ds_entry[extra_split] = measure_source_split(vb_path, extra_dir, args.jobs, args.timeout, False)

            datasets_out[ds] = ds_entry

    conformance = read_conformance(REPO_ROOT)
    benchmarks = read_benchmarks(REPO_ROOT)
    meta = git_meta(REPO_ROOT)
    entry = build_history_entry(meta, datasets_out, conformance)
    history = update_history(store_path, entry)

    payload = {
        "schema": SCHEMA_VERSION,
        "meta": meta,
        "datasets": datasets_out,
        "conformance": conformance,
        "benchmarks": benchmarks,
        "history": history,
    }

    args.out.mkdir(parents=True, exist_ok=True)
    cov_path = args.out / "coverage.json"
    html_path = args.out / "index.html"
    cov_path.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")
    html_path.write_text(render_html(payload), encoding="utf-8")
    print(f"wrote {cov_path} and {html_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
