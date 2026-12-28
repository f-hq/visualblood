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
from datetime import datetime, timezone
import hashlib
import json
import os
import platform
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import time

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parents[1]
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from render import render_html  # noqa: E402

SCHEMA_VERSION = 1
DEFAULT_DATASETS = ("f-office-docm", "f-office-xlsm", "f-office-vba-source")
DEFAULT_CLI = Path(os.environ.get("F_DATASET_CLI", str(REPO_ROOT.parent / "f-dataset" / "dist" / "cli" / "main.js")))
DEFAULT_EXCLUSIONS = SCRIPT_DIR / "excluded_visible.json"
EXCLUSION_REASONS = (
    "broken_syntax",
    "compiled_stub",
    "missing_external_ref",
    "win32_declare_only",
    "unsupported_cp0",
)
IGNORE_SUFFIXES = {".json", ".txt", ".md"}

OS_IO_MARKERS = (
    "statement 'open'",
    "statement 'name'",
    "statement 'close'",
    "statement 'print'",
    "statement 'print #'",
    "statement 'write'",
    "statement 'write #'",
    "statement 'input'",
    "statement 'input #'",
    "statement 'line'",
    "statement 'line input'",
    "statement 'put'",
    "statement 'get'",
    "library name 'dir'",
    "library name 'dir$'",
    "library name 'shell'",
    "library name 'getobject'",
    "library name 'chdir'",
    "library name 'chdrive'",
    "library name 'getattr'",
    "library name 'setattr'",
    "library name 'environ'",
    "library name 'environ$'",
    "library name 'appactivate'",
    "library name 'sendkeys'",
    "library name 'macscript'",
    "library name 'kill'",
    "library name 'mkdir'",
    "library name 'rmdir'",
    "library name 'filecopy'",
    "library name 'curdir'",
    "library name 'curdir$'",
    "library name 'freefile'",
    "library name 'getsetting'",
    "library name 'savesetting'",
    "library name 'deletesetting'",
    "library name 'getallsettings'",
    "library name 'eof'",
    "library name 'lof'",
    "library name 'loc'",
    "library name 'filelen'",
    "library name 'filedatetime'",
    "library name 'fileattr'",
    "library name 'seek'",
    "library name 'reset'",
    "file number",
    "close #",
)

_OS_IO_REGEXES = (
    re.compile(r"\[(?:parse|bind)/vb2901\].*\b(?:file number|close\s*#|#\d+)\b", re.IGNORECASE),
    re.compile(r"\[parse/vb2911\]\s+statement\s+'(?:open|name|close|print|write|input|line|line input|put|get)'", re.IGNORECASE),
    re.compile(r"\[bind/vb2920\]\s+library name\s+'(?:dir|dir\$|shell|getobject|chdir|chdrive|getattr|setattr|environ|environ\$|appactivate|sendkeys|macscript|kill|mkdir|rmdir|filecopy|curdir|curdir\$|freefile|getsetting|savesetting|deletesetting|getallsettings|eof|lof|loc|filelen|filedatetime|fileattr|seek|reset)'", re.IGNORECASE),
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
)

TIMEOUT_MARKER = "timeout after "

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
    """Bucket one sanitized blocker message into an honest category."""
    low = message.lower()
    if TIMEOUT_MARKER in low:
        return "timed_out"
    if any(marker in low for marker in PROTECTED_OR_EMPTY_MARKERS):
        return "protected_or_empty_or_damaged"
    if any(marker in low for marker in OS_IO_MARKERS) or any(rx.search(message) for rx in _OS_IO_REGEXES):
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
        for path in split_dir.rglob("*")
        if path.is_file()
        and not any(part.startswith(".") for part in path.relative_to(split_dir).parts)
        and path.suffix.lower() not in IGNORE_SUFFIXES
    )


def _pull_split(cli_path: Path, dataset: str, split: str, dest: Path) -> Path:
    if not os.environ.get("F_DATASET_URL") or not os.environ.get("F_DATASET_TOKEN"):
        raise RuntimeError("Set F_DATASET_URL and F_DATASET_TOKEN in the environment")
    if not cli_path.is_file():
        raise FileNotFoundError(f"f-dataset CLI not found: {cli_path}")
    last_err: subprocess.CalledProcessError | None = None
    for attempt in range(8):
        concurrency = "3" if attempt == 0 else ("2" if attempt < 4 else "1")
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
            time.sleep(1.5)
    if last_err is not None:
        raise last_err
    if not dest.is_dir() or not _collect_files(dest):
        raise FileNotFoundError(f"No files pulled for split '{split}' into: {dest}")
    return dest


def _is_crash(rc: int, err: str) -> bool:
    """True when a subprocess died by signal, trap, or internal engine error (exit 70)."""
    return rc < 0 or rc >= 128 or rc == 70 or "blood trap:" in err.lower()


def _is_damaged_inspect(rc: int, err: str) -> bool:
    """True only for clean container-damage rejections (never crashes, signals, or timeouts)."""
    if _is_crash(rc, err) or rc == 124 or rc == 0:
        return False
    low = err.lower()
    if "protected with a password" in low or "locked for viewing" in low or "protectedproject" in low:
        return False
    return rc in (3, 6) and any(
        m in low
        for m in (
            "damaged",
            "ovbaerror",
            "cfberror",
            "ziperror",
            "not a zip",
            "not a compound file",
            "corrupt",
            "truncated",
            "vba project",
            "vbaproject.bin",
            "invalid",
        )
    )


def _json_loads_no_dups(text: str) -> object:
    def _check(pairs: list[tuple[str, object]]) -> dict[str, object]:
        out: dict[str, object] = {}
        for k, v in pairs:
            if k in out:
                raise ValueError(f"Duplicate JSON key in exclusion manifest: {k!r}")
            out[k] = v
        return out

    return json.loads(text, object_pairs_hook=_check)


def load_exclusions(path: Path | None) -> dict[str, dict[str, dict[str, str]]]:
    """Load strictly-visible exclusion manifest keyed by dataset -> filename -> {reason, note}."""
    if path is None or not path.is_file():
        return {}
    payload = _json_loads_no_dups(path.read_text(encoding="utf-8"))
    if not isinstance(payload, dict) or payload.get("split") != "visible":
        raise ValueError(f"Exclusion manifest must declare split == 'visible': {path}")
    raw_datasets = payload.get("datasets", {})
    if not isinstance(raw_datasets, dict):
        raise ValueError(f"Invalid datasets map in exclusion manifest: {path}")
    cleaned: dict[str, dict[str, dict[str, str]]] = {}
    for ds_name, entries in raw_datasets.items():
        if not isinstance(entries, dict):
            raise ValueError(f"Invalid dataset entry map for {ds_name!r} in exclusion manifest: {path}")
        ds_map: dict[str, dict[str, str]] = {}
        for filename, meta in entries.items():
            if not isinstance(meta, dict):
                raise ValueError(f"Invalid exclusion entry for {ds_name}: {meta!r}")
            unknown_keys = set(meta.keys()) - {"reason", "note"}
            if unknown_keys:
                raise ValueError(f"Unknown keys {sorted(unknown_keys)!r} in exclusion entry {ds_name}/{filename}")
            reason = str(meta.get("reason") or "")
            if reason not in EXCLUSION_REASONS:
                raise ValueError(f"Invalid exclusion reason {reason!r} in {ds_name}")
            note = str(meta.get("note") or "").strip()
            if not note:
                raise ValueError(f"Missing non-empty note for exclusion entry {ds_name}/{filename}")
            ds_map[str(filename)] = {"reason": reason, "note": note}
        cleaned[str(ds_name)] = ds_map
    return cleaned


def measure_office_split(
    vb: Path,
    split_dir: Path,
    host: str,
    jobs: int,
    timeout: int,
    record_blockers: bool,
    top_n: int = 15,
    exclusions: dict[str, dict[str, str]] | None = None,
) -> dict:
    """Measure inspect, standalone check, and host check for an Office split."""
    files = _collect_files(split_dir)
    # Strict hygiene rule: exclusions apply ONLY to visible splits (record_blockers=True).
    active_exclusions = exclusions if (record_blockers and exclusions) else {}
    with ThreadPoolExecutor(jobs) as pool:
        ins_res = list(pool.map(lambda p: _run_vb(vb, ["inspect"], p, timeout), files))
        chk_res = list(pool.map(lambda p: _run_vb(vb, ["check"], p, timeout), files))
        host_res = list(pool.map(lambda p: _run_vb(vb, ["check", "--host", host], p, timeout), files))

    protected = 0
    damaged = 0
    inspect_timeouts = 0
    inspect_crashes = 0
    ins_ok = 0
    damaged_indices: set[int] = set()
    timeout_indices: set[int] = set()
    for idx, (rc, err) in enumerate(ins_res):
        if rc == 0:
            ins_ok += 1
        elif rc == 124:
            inspect_timeouts += 1
            timeout_indices.add(idx)
        elif _is_crash(rc, err):
            inspect_crashes += 1
        else:
            low = err.lower()
            if "protected with a password" in low or "locked for viewing" in low or "protectedproject" in low:
                protected += 1
            elif _is_damaged_inspect(rc, err):
                damaged += 1
                damaged_indices.add(idx)
            else:
                inspect_crashes += 1

    unlocked = len(files) - protected
    check_pass = sum(1 for rc, _ in chk_res if rc == 0)
    check_standalone_timeouts = sum(1 for rc, _ in chk_res if rc == 124)

    # Single disjoint per-file disposition for `vb check --host` so denominators never
    # double-subtract and timeouts/crashes/internal errors ALWAYS stay in the denominator as failures.
    check_host_pass = 0
    check_host_timeouts = 0
    check_host_crashes = 0
    no_std_module = 0
    damaged_host_fail = 0
    excluded_broken = 0
    other_failures = 0
    excluded_by_reason: Counter[str] = Counter()
    excluded_indices: set[int] = set()
    no_std_indices: set[int] = set()
    readable_indices: set[int] = set()
    raw_readable_indices: set[int] = set()
    for idx, path in enumerate(files):
        rc, err = host_res[idx]
        if rc == 0:
            check_host_pass += 1
            readable_indices.add(idx)
            raw_readable_indices.add(idx)
        elif rc == 124:
            # Timeouts always stay in both denominators as failures.
            check_host_timeouts += 1
            readable_indices.add(idx)
            raw_readable_indices.add(idx)
        elif _is_crash(rc, err):
            # Signals, Blood traps, and internal defects (rc 70) NEVER leave the denominator.
            check_host_crashes += 1
            readable_indices.add(idx)
            raw_readable_indices.add(idx)
        elif "file has no standard module" in err.lower():
            no_std_module += 1
            no_std_indices.add(idx)
        elif idx in damaged_indices:
            damaged_host_fail += 1
        else:
            raw_readable_indices.add(idx)
            entry = active_exclusions.get(path.name)
            if entry is not None:
                excluded_indices.add(idx)
                excluded_broken += 1
                excluded_by_reason[entry["reason"]] += 1
            else:
                other_failures += 1
                readable_indices.add(idx)

    for reason in EXCLUSION_REASONS:
        excluded_by_reason.setdefault(reason, 0)

    unlocked_non_empty = max(0, unlocked - no_std_module)
    raw_check_readable = len(files) - no_std_module - damaged_host_fail
    check_readable = raw_check_readable - excluded_broken
    check_standalone_pass_readable = sum(1 for idx in readable_indices if chk_res[idx][0] == 0)
    check_standalone_pass_raw = sum(1 for idx in raw_readable_indices if chk_res[idx][0] == 0)
    assert check_readable == check_host_pass + check_host_timeouts + check_host_crashes + other_failures
    assert check_standalone_pass_readable <= check_readable
    assert check_standalone_pass_raw <= raw_check_readable

    base = {
        "total": len(files),
        "inspect_ok": ins_ok,
        "protected": protected,
        "view_locked": protected,
        "damaged": damaged,
        "damaged_host_fail": damaged_host_fail,
        "inspect_crashes": inspect_crashes,
        "no_std_module": no_std_module,
        "timed_out": inspect_timeouts,
        "inspect_timeouts": inspect_timeouts,
        "check_standalone_timeouts": check_standalone_timeouts,
        "check_host_timeouts": check_host_timeouts,
        "check_host_crashes": check_host_crashes,
        "unlocked": unlocked,
        "pass_count": check_host_pass,
        "check_standalone_pass": check_pass,
        "check_standalone_pass_readable": check_standalone_pass_readable,
        "check_standalone_pass_raw": check_standalone_pass_raw,
        "check_host_pass": check_host_pass,
        "unlocked_non_empty": unlocked_non_empty,
        "raw_check_readable": raw_check_readable,
        "check_readable": check_readable,
        "excluded_broken": excluded_broken,
        "excluded_by_reason": {r: int(excluded_by_reason[r]) for r in EXCLUSION_REASONS},
    }
    if not record_blockers:
        # Strict privacy rule for validation and holdout splits: aggregate counts only,
        # and never apply visible-split exclusions.
        base.pop("excluded_broken", None)
        base.pop("excluded_by_reason", None)
        return base

    buckets: Counter[str] = Counter()
    blocker_counts: Counter[str] = Counter()
    for idx, (rc, err) in enumerate(host_res):
        if rc == 0 or idx in excluded_indices:
            continue
        msg = sanitize_blocker(err)
        blocker_counts[msg] += 1
        bucket = "timed_out" if rc == 124 else classify_blocker(msg)
        buckets[bucket] += 1

    for bucket_name in ("protected_or_empty_or_damaged", "timed_out", "sandbox_os_io", "fixable_vba_or_host"):
        buckets.setdefault(bucket_name, 0)

    top_blockers = [
        {"message": msg, "count": count, "bucket": classify_blocker(msg)}
        for msg, count in sorted(blocker_counts.items(), key=lambda kv: (-kv[1], kv[0]))[:top_n]
    ]
    base["buckets"] = dict(sorted(buckets.items(), key=lambda kv: (-kv[1], kv[0])))
    base["top_blockers"] = top_blockers
    return base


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
    timed_out = sum(1 for rc, _ in chk_res if rc == 124)
    if not record_blockers:
        return {"total": len(files), "pass_count": passed, "check_pass": passed, "timed_out": timed_out}
    counts: Counter[str] = Counter(sanitize_blocker(err) for rc, err in chk_res if rc != 0)
    top_blockers = [
        {"message": msg, "count": count, "bucket": classify_blocker(msg)}
        for msg, count in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[:top_n]
    ]
    return {
        "total": len(files),
        "pass_count": passed,
        "check_pass": passed,
        "timed_out": timed_out,
        "top_blockers": top_blockers,
    }


def _observation_row_count(path: Path) -> int | None:
    if not path.is_file():
        return None
    payload = json.loads(path.read_text(encoding="utf-8"))
    rows = payload.get("result", {}).get("rows", [])
    return len(rows) if isinstance(rows, list) else None


def read_conformance(
    repo_root: Path,
    measured_results: dict | None = None,
    expected_commit: str | None = None,
    expected_sha256: str | None = None,
) -> dict:
    """Return conformance metadata without inferring pass counts from static JSON rows."""
    excel_total = _observation_row_count(repo_root / "tests" / "conformance" / "observations" / "vba71-win64-excel-en-SG.json")
    vbs_total = _observation_row_count(repo_root / "tests" / "conformance" / "observations" / "vbscript-win64-en-SG.json")
    probes_total = _observation_row_count(repo_root / "tests" / "probes" / "observations" / "vba71-win64-excel-en-SG.json")

    def _entry(key: str, fallback_total: int | None) -> dict:
        raw = (measured_results or {}).get(key)
        if not isinstance(raw, dict) or raw.get("pass_count") is None or raw.get("total") is None:
            return {
                "status": "unmeasured",
                "pass_count": None,
                "total": fallback_total,
                "known_differences": None,
            }
        stale = False
        if expected_commit and raw.get("source_commit") and raw["source_commit"] != expected_commit:
            stale = True
        if expected_sha256 and raw.get("binary_sha256") and raw["binary_sha256"] != expected_sha256:
            stale = True
        return {
            "status": "stale" if stale else str(raw.get("status") or "measured"),
            "pass_count": int(raw["pass_count"]),
            "total": int(raw["total"]),
            "known_differences": int(raw["known_differences"]) if raw.get("known_differences") is not None else None,
        }

    excel_entry = _entry("excel_vba71", excel_total)
    vbs_entry = _entry("vbscript", vbs_total)
    probes_entry = _entry("probes", probes_total)
    word_entry = _entry("word_scenarios", None)
    excel_host_entry = _entry("excel_scenarios", None)
    fileio_entry = _entry("fileio_scenarios", None)

    return {
        "excel_vba71": excel_entry,
        "vbscript": vbs_entry,
        "probes": probes_entry,
        "word_scenarios": word_entry,
        "excel_scenarios": excel_host_entry,
        "fileio_scenarios": fileio_entry,
        "known_differences": excel_entry["known_differences"],
    }


def run_conformance_suites(repo_root: Path, vb_path: Path, meta: dict) -> dict:
    """Execute conformance suites and Word scenario checks, returning measured counts."""
    results: dict[str, dict] = {}
    stamp = {
        "source_commit": meta.get("source_commit") or meta.get("commit"),
        "binary_sha256": meta.get("binary_sha256"),
        "measured_at": meta.get("measured_at"),
    }

    # Excel VBA 7.1 and VBScript conformance via run_conformance.py
    proc = subprocess.run(
        ["python3", "tools/diff/run_conformance.py", "--profile", "all", "--vb", str(vb_path)],
        cwd=repo_root,
        capture_output=True,
        text=True,
        check=False,
    )
    out = proc.stdout + "\n" + proc.stderr
    m_xl = re.search(r"(\d+)/(\d+)\s+cases match vba71-win64-excel-en-SG.*?,\s*(\d+)\s+known differences?", out)
    if m_xl:
        results["excel_vba71"] = {
            "status": "measured",
            "pass_count": int(m_xl.group(1)),
            "total": int(m_xl.group(2)),
            "known_differences": int(m_xl.group(3)),
            **stamp,
        }
    m_vbs = re.search(r"(\d+)/(\d+)\s+scripts match vbscript-win64-en-SG", out)
    if m_vbs:
        results["vbscript"] = {
            "status": "measured",
            "pass_count": int(m_vbs.group(1)),
            "total": int(m_vbs.group(2)),
            "known_differences": 0,
            **stamp,
        }

    # Core VBA probes
    with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as tf:
        probes_tmp = Path(tf.name)
    try:
        p_run = subprocess.run(
            [str(vb_path), "run", "tests/probes/VbaProbes.bas", "--entry", "VbaProbes.ProbeReport"],
            cwd=repo_root,
            capture_output=True,
            text=True,
            check=False,
        )
        if p_run.returncode == 0:
            probes_tmp.write_text(p_run.stdout, encoding="utf-8")
            p_cmp = subprocess.run(
                [
                    "python3",
                    "tools/diff/compare.py",
                    "--reference",
                    "tests/probes/observations/vba71-win64-excel-en-SG.json",
                    "--candidate",
                    str(probes_tmp),
                    "--source",
                    "tests/probes/VbaProbes.bas",
                    "--profile",
                    "vba71-win64-excel-en-SG",
                    "--format",
                    "scorecard",
                ],
                cwd=repo_root,
                capture_output=True,
                text=True,
                check=False,
            )
            m_pr = re.search(r"\*\*(\d+)/(\d+)\*\*\s+rows matched", p_cmp.stdout)
            if m_pr:
                passed, total = int(m_pr.group(1)), int(m_pr.group(2))
                results["probes"] = {
                    "status": "measured",
                    "pass_count": passed,
                    "total": total,
                    "known_differences": max(0, total - passed),
                    **stamp,
                }
    finally:
        probes_tmp.unlink(missing_ok=True)

    # Word editing scenarios via check-word.sh (only if word_runner is built or script succeeds)
    w_proc = subprocess.run(
        ["sh", "tools/check-word.sh"],
        cwd=repo_root,
        capture_output=True,
        text=True,
        check=False,
    )
    w_out = w_proc.stdout + "\n" + w_proc.stderr
    m_w = re.search(r"(\d+)\s*(?:/|of)\s*(\d+)\s+(?:word\s+)?scenarios?", w_out, re.IGNORECASE)
    if m_w:
        passed, total = int(m_w.group(1)), int(m_w.group(2))
        results["word_scenarios"] = {
            "status": "measured",
            "pass_count": passed,
            "total": total,
            "known_differences": max(0, total - passed),
            **stamp,
        }

    # Excel editing scenarios via check-excel.sh
    x_proc = subprocess.run(
        ["sh", "tools/check-excel.sh"],
        cwd=repo_root,
        capture_output=True,
        text=True,
        check=False,
    )
    x_out = x_proc.stdout + "\n" + x_proc.stderr
    m_x = re.search(r"(\d+)\s*(?:/|of)\s*(\d+)\s+excel\s+scenarios?", x_out, re.IGNORECASE)
    if m_x:
        passed, total = int(m_x.group(1)), int(m_x.group(2))
        results["excel_scenarios"] = {
            "status": "measured",
            "pass_count": passed,
            "total": total,
            "known_differences": max(0, total - passed),
            **stamp,
        }
    m_f = re.search(r"File I/O parity:\s*(\d+)\s*/\s*(\d+)", x_out, re.IGNORECASE)
    if m_f:
        passed, total = int(m_f.group(1)), int(m_f.group(2))
        results["fileio_scenarios"] = {
            "status": "measured",
            "pass_count": passed,
            "total": total,
            "known_differences": max(0, total - passed),
            **stamp,
        }
    return results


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


def binary_sha256(vb_path: Path | None) -> str:
    if vb_path is None or not vb_path.is_file():
        return ""
    h = hashlib.sha256()
    with vb_path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def blood_version() -> str:
    try:
        proc = subprocess.run(
            ["blood", "--version"],
            capture_output=True,
            text=True,
            check=False,
        )
        return proc.stdout.splitlines()[0].strip() if proc.returncode == 0 and proc.stdout.strip() else "unknown"
    except OSError:
        return "unknown"


def host_profile() -> str:
    return f"{platform.system().lower()}-{platform.machine().lower()}"


def git_meta(repo_root: Path, vb_path: Path | None = None) -> dict:
    def _git(*args: str) -> str:
        proc = subprocess.run(
            ["git", *args],
            cwd=repo_root,
            capture_output=True,
            text=True,
            check=False,
        )
        return proc.stdout.strip() if proc.returncode == 0 else ""

    commit = _git("rev-parse", "--short", "HEAD") or "unknown"
    return {
        "commit": commit,
        "source_commit": commit,
        "date": _git("show", "-s", "--format=%cs", "HEAD") or "unknown",
        "measured_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "subject": _git("show", "-s", "--format=%s", "HEAD") or "",
        "binary_sha256": binary_sha256(vb_path),
        "blood_version": blood_version(),
        "host_profile": host_profile(),
    }


def _history_key(item: dict) -> tuple[str, str]:
    commit = str(item.get("source_commit") or item.get("commit") or "")
    sha = str(item.get("binary_sha256") or "")
    return (commit, sha)


def update_history(history_path: Path | None, entry: dict) -> list[dict]:
    """Append or replace by (commit, binary_sha256), returning entries oldest -> newest."""
    items: list[dict] = []
    if history_path and history_path.is_file():
        loaded = json.loads(history_path.read_text(encoding="utf-8"))
        if isinstance(loaded, list):
            items = loaded

    by_key: dict[tuple[str, str], dict] = {}
    for item in items:
        key = _history_key(item)
        if key[0]:
            by_key[key] = item
    by_key[_history_key(entry)] = entry

    ordered = sorted(
        by_key.values(),
        key=lambda item: (
            str(item.get("date") or ""),
            str(item.get("measured_at") or ""),
            str(item.get("commit") or ""),
            str(item.get("binary_sha256") or ""),
        ),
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

    def _opt_int(section: dict, key: str) -> int | None:
        val = (section.get(key) or {}).get("pass_count")
        return int(val) if val is not None else None

    return {
        "commit": meta["commit"],
        "source_commit": meta.get("source_commit", meta["commit"]),
        "binary_sha256": meta.get("binary_sha256", ""),
        "blood_version": meta.get("blood_version", "unknown"),
        "host_profile": meta.get("host_profile", "unknown"),
        "date": meta["date"],
        "measured_at": meta.get("measured_at", meta["date"]),
        "subject": meta["subject"],
        "docm_pass": int(docm_v.get("check_host_pass", 0)),
        "docm_total": int(docm_v.get("total", 0)),
        "docm_unlocked": int(docm_v.get("unlocked", 0)),
        "docm_view_locked": int(docm_v.get("view_locked", docm_v.get("protected", 0))),
        "docm_check_readable": int(docm_v.get("check_readable", docm_v.get("unlocked_non_empty", docm_v.get("total", 0)))),
        "docm_readable": int(docm_v.get("check_readable", docm_v.get("unlocked_non_empty", docm_v.get("unlocked", 0)))),
        "docm_inspect_ok": int(docm_v.get("inspect_ok", 0)),
        "docm_timed_out": int(docm_v.get("timed_out", 0)),
        "docm_excluded_broken": int(docm_v.get("excluded_broken", 0)),
        "docm_excluded_by_reason": dict(docm_v.get("excluded_by_reason", {})),
        "xlsm_pass": int(xlsm_v.get("check_host_pass", 0)),
        "xlsm_total": int(xlsm_v.get("total", 0)),
        "xlsm_unlocked": int(xlsm_v.get("unlocked", 0)),
        "xlsm_view_locked": int(xlsm_v.get("view_locked", xlsm_v.get("protected", 0))),
        "xlsm_check_readable": int(xlsm_v.get("check_readable", xlsm_v.get("unlocked_non_empty", xlsm_v.get("total", 0)))),
        "xlsm_readable": int(xlsm_v.get("check_readable", xlsm_v.get("unlocked_non_empty", xlsm_v.get("unlocked", 0)))),
        "xlsm_timed_out": int(xlsm_v.get("timed_out", 0)),
        "xlsm_excluded_broken": int(xlsm_v.get("excluded_broken", 0)),
        "xlsm_excluded_by_reason": dict(xlsm_v.get("excluded_by_reason", {})),
        "vba_source_pass": int(src_v.get("check_pass", 0)),
        "vba_source_total": int(src_v.get("total", 0)),
        "excel_conformance": _opt_int(conformance, "excel_vba71"),
        "vbscript_conformance": _opt_int(conformance, "vbscript"),
        "probes_conformance": _opt_int(conformance, "probes"),
        "word_scenarios_conformance": _opt_int(conformance, "word_scenarios"),
        "excel_scenarios_conformance": _opt_int(conformance, "excel_scenarios"),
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
    parser.add_argument("--run-conformance", action="store_true", help="Execute live conformance and Word scenario checks")
    parser.add_argument("--conformance-results", type=Path, default=None, help="Path to JSON file of measured conformance results")
    parser.add_argument("--jobs", type=int, default=8, help="Parallel worker count")
    parser.add_argument("--timeout", type=int, default=30, help="Per-file timeout in seconds")
    parser.add_argument("--cli", type=Path, default=DEFAULT_CLI, help="Path to f-dataset CLI main.js")
    parser.add_argument(
        "--exclusions",
        type=Path,
        default=DEFAULT_EXCLUSIONS,
        help="Path to visible-split broken/external exclusion manifest JSON",
    )
    args = parser.parse_args(argv)

    datasets_list = [d.strip() for d in args.datasets.split(",") if d.strip()]
    store_path = args.store or (args.out / "history.json")
    all_exclusions = load_exclusions(args.exclusions)
    datasets_out: dict[str, dict] = {}
    measured_conf: dict | None = None
    if args.conformance_results is not None and args.conformance_results.is_file():
        measured_conf = json.loads(args.conformance_results.read_text(encoding="utf-8"))

    with tempfile.TemporaryDirectory(prefix="vb-coverage-") as tmp:
        tmp_root = Path(tmp)
        vb_path = args.vb or build_vb(REPO_ROOT, tmp_root / "vb")
        meta = git_meta(REPO_ROOT, vb_path)

        for ds in datasets_list:
            ds_entry: dict[str, dict] = {}
            vis_dir = _pull_split(args.cli, ds, "visible", tmp_root / ds)
            if ds == "f-office-docm":
                ds_entry["visible"] = measure_office_split(
                    vb_path, vis_dir, "word", args.jobs, args.timeout, True, exclusions=all_exclusions.get(ds)
                )
            elif ds == "f-office-xlsm":
                ds_entry["visible"] = measure_office_split(
                    vb_path, vis_dir, "excel", args.jobs, args.timeout, True, exclusions=all_exclusions.get(ds)
                )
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

        if args.run_conformance:
            measured_conf = run_conformance_suites(REPO_ROOT, vb_path, meta)

    conformance = read_conformance(
        REPO_ROOT,
        measured_results=measured_conf,
        expected_commit=meta.get("source_commit"),
        expected_sha256=meta.get("binary_sha256"),
    )
    benchmarks = read_benchmarks(REPO_ROOT)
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
