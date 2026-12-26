#!/usr/bin/env python3
"""Run a visible-split census over the wild VBA/Office corpora in f-dataset.

    F_DATASET_URL=... F_DATASET_TOKEN=... tools/check_wild_corpus.py [--vb target/vb]

Pulls ONLY `--tag split:visible` for `f-office-xlsm`, `f-office-docm`, and
`f-office-vba-source` into a temporary directory, runs `vb inspect` and `vb check`
in parallel, prints pass-rate tables and the top remaining blockers, and deletes the
temporary directory on exit. Never touches validation or holdout splits, and never
prints credentials or third-party source contents.
"""

from __future__ import annotations

import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile

DATASETS = ("f-office-xlsm", "f-office-docm", "f-office-vba-source")
OFFICE_DATASETS = ("f-office-xlsm", "f-office-docm")
IGNORE_SUFFIXES = {".json", ".txt", ".md"}
REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_CLI = Path(os.environ.get("F_DATASET_CLI", str(REPO_ROOT.parent / "f-dataset" / "dist" / "cli" / "main.js")))


def normalize_error(stderr: str) -> str:
    """Collapse per-file paths and line numbers into a stable blocker bucket."""
    lines = [line.strip() for line in stderr.splitlines() if line.strip()]
    if not lines:
        return "(no stderr)"
    # Prefer the first non-warning diagnostic line when present.
    chosen = next((line for line in lines if "warning:" not in line), lines[0])
    chosen = re.sub(r"^[^:]+:\d+:\d+:\s*", "", chosen)
    chosen = re.sub(r"^vb:\s*[^:]+:\s*", "", chosen)
    return chosen[:120]


def collect_files(dataset_dir: Path) -> list[Path]:
    visible_dir = dataset_dir / "visible"
    if not visible_dir.is_dir():
        raise FileNotFoundError(f"Missing visible split directory: {visible_dir}")
    return sorted(
        path
        for path in visible_dir.iterdir()
        if path.is_file() and path.suffix.lower() not in IGNORE_SUFFIXES
    )


def run_vb(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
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


def pull_visible_splits(target_dir: Path, cli_path: Path, datasets: tuple[str, ...] = DATASETS) -> None:
    if not os.environ.get("F_DATASET_URL") or not os.environ.get("F_DATASET_TOKEN"):
        raise RuntimeError("Set F_DATASET_URL and F_DATASET_TOKEN in the environment")
    if not cli_path.is_file():
        raise FileNotFoundError(f"f-dataset CLI not found: {cli_path}")
    for ds in datasets:
        dest = target_dir / ds
        last_err: subprocess.CalledProcessError | None = None
        for attempt in range(3):
            concurrency = "3" if attempt == 0 else "2"
            try:
                subprocess.run(
                    ["node", str(cli_path), "pull", "--concurrency", concurrency, "--tag", "split:visible", ds, str(dest)],
                    check=True,
                )
                last_err = None
                break
            except subprocess.CalledProcessError as exc:
                last_err = exc
                if attempt < 2:
                    print(f"warning: pull failed for {ds} (attempt {attempt + 1}/3); retrying...", file=sys.stderr)
        if last_err is not None:
            raise last_err


def run_census(root: Path, vb: Path, jobs: int, timeout: int, top_n: int, datasets: tuple[str, ...] = DATASETS) -> int:
    print("| Dataset | Files | Inspect (all) | Protected | Inspect (unlocked) | Check pass | Check (`--host word/excel`) |")
    print("|---|---:|---:|---:|---:|---:|---:|")

    total_files = 0
    total_check_ok = 0
    check_blockers: Counter[str] = Counter()
    word_check_blockers: Counter[str] = Counter()
    excel_check_blockers: Counter[str] = Counter()
    inspect_blockers: Counter[str] = Counter()

    for ds in datasets:
        ds_dir = root / ds
        if not (ds_dir / "visible").is_dir():
            continue
        files = collect_files(ds_dir)
        total_files += len(files)

        inspect_cell = "—"
        protected_cell = "—"
        unlocked_cell = "—"
        if ds in OFFICE_DATASETS:
            with ThreadPoolExecutor(jobs) as pool:
                ins_res = list(pool.map(lambda p: run_vb(vb, ["inspect"], p, timeout), files))
            ins_ok = sum(1 for rc, _ in ins_res if rc == 0)
            protected = 0
            for rc, err in ins_res:
                if rc != 0:
                    bucket = normalize_error(err)
                    inspect_blockers[bucket] += 1
                    if "protected with a password or locked for viewing" in bucket:
                        protected += 1
            unlocked_total = len(files) - protected
            unlocked_pct = (100.0 * ins_ok / unlocked_total) if unlocked_total else 0.0
            inspect_cell = f"{ins_ok}/{len(files)} ({100.0 * ins_ok / len(files):.1f}%)"
            protected_cell = str(protected)
            unlocked_cell = f"{ins_ok}/{unlocked_total} ({unlocked_pct:.1f}%)"

        with ThreadPoolExecutor(jobs) as pool:
            chk_res = list(pool.map(lambda p: run_vb(vb, ["check"], p, timeout), files))
        chk_ok = sum(1 for rc, _ in chk_res if rc == 0)
        total_check_ok += chk_ok
        for rc, err in chk_res:
            if rc != 0:
                check_blockers[normalize_error(err)] += 1

        host_cell = "—"
        if ds == "f-office-docm":
            with ThreadPoolExecutor(jobs) as pool:
                word_res = list(pool.map(lambda p: run_vb(vb, ["check", "--host", "word"], p, timeout), files))
            word_ok = sum(1 for rc, _ in word_res if rc == 0)
            for rc, err in word_res:
                if rc != 0:
                    word_check_blockers[normalize_error(err)] += 1
            host_cell = f"{word_ok}/{len(files)} ({100.0 * word_ok / len(files):.1f}%)"
        elif ds == "f-office-xlsm":
            with ThreadPoolExecutor(jobs) as pool:
                excel_res = list(pool.map(lambda p: run_vb(vb, ["check", "--host", "excel"], p, timeout), files))
            excel_ok = sum(1 for rc, _ in excel_res if rc == 0)
            for rc, err in excel_res:
                if rc != 0:
                    excel_check_blockers[normalize_error(err)] += 1
            host_cell = f"{excel_ok}/{len(files)} ({100.0 * excel_ok / len(files):.1f}%)"

        chk_cell = f"{chk_ok}/{len(files)} ({100.0 * chk_ok / len(files):.1f}%)"
        print(f"| `{ds}` | {len(files)} | {inspect_cell} | {protected_cell} | {unlocked_cell} | {chk_cell} | {host_cell} |")

    overall_pct = (100.0 * total_check_ok / total_files) if total_files else 0.0
    print(f"\nOverall `vb check`: **{total_check_ok}/{total_files} ({overall_pct:.1f}%)**")

    if inspect_blockers:
        print("\n## Inspect non-zero outcomes")
        for msg, count in inspect_blockers.most_common(10):
            print(f"- {count:4d}  {msg}")

    print(f"\n## Top {top_n} `vb check` blockers")
    for msg, count in check_blockers.most_common(top_n):
        print(f"- {count:4d}  {msg}")

    if word_check_blockers:
        print(f"\n## Top {top_n} `f-office-docm` `vb check --host word` blockers")
        for msg, count in word_check_blockers.most_common(top_n):
            print(f"- {count:4d}  {msg}")

    if excel_check_blockers:
        print(f"\n## Top {top_n} `f-office-xlsm` `vb check --host excel` blockers")
        for msg, count in excel_check_blockers.most_common(top_n):
            print(f"- {count:4d}  {msg}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--vb", type=Path, default=REPO_ROOT / "target" / "vb", help="Path to vb binary")
    parser.add_argument("--dir", type=Path, default=None, help="Existing directory with pulled visible splits (skips pull and deletion)")
    parser.add_argument("--f-dataset-cli", type=Path, default=DEFAULT_CLI, help="Path to f-dataset dist/cli/main.js")
    parser.add_argument("--datasets", nargs="+", choices=DATASETS, default=list(DATASETS), help="Datasets to check")
    parser.add_argument("--jobs", type=int, default=max(4, os.cpu_count() or 4), help="Parallel worker count")
    parser.add_argument("--timeout", type=int, default=20, help="Per-file timeout in seconds")
    parser.add_argument("--top", type=int, default=20, help="Number of top blockers to display")
    args = parser.parse_args(argv)
    selected = tuple(args.datasets)

    if not args.vb.is_file():
        print(f"error: vb binary not found at {args.vb}", file=sys.stderr)
        return 2

    try:
        if args.dir is not None:
            return run_census(args.dir, args.vb, args.jobs, args.timeout, args.top, selected)
        with tempfile.TemporaryDirectory(prefix="vb-wild-") as tmp:
            root = Path(tmp)
            pull_visible_splits(root, args.f_dataset_cli, selected)
            return run_census(root, args.vb, args.jobs, args.timeout, args.top, selected)
    except (OSError, RuntimeError, FileNotFoundError, subprocess.SubprocessError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
