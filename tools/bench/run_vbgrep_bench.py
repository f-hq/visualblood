#!/usr/bin/env python3
"""Compare vbgrep.bas with Python, GNU grep and ripgrep on a 50 MB log.

Every timing is the wall time of a whole process that reads the log from the page cache. Startup
is a large part of the time of the two native tools, which finish in a few milliseconds.

`bench_runner.py` does the paired ABBA timing and the verdict, and refuses a ratio unless both
programs print the expected count. One JSON receipt keeps every sample.
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import os
import platform
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import bench_runner
import run_linux_showcase as showcase

REPO_ROOT = showcase.REPO_ROOT
CASE_DIR = REPO_ROOT / "bench" / "cases" / "vbgrep"
CAPTURES = REPO_ROOT / "tests" / "captures"
BUILD = showcase.BUILDS[0]


@dataclass(frozen=True)
class Tool:
    key: str
    label: str
    version: str
    command: tuple[str, ...]


def load_manifest() -> dict[str, Any]:
    return json.loads((CASE_DIR / "manifest.json").read_text(encoding="utf-8"))


def load_generator():
    spec = importlib.util.spec_from_file_location("vbgrep_gen_log", CASE_DIR / "gen_log.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def ensure_log(path: Path, manifest: dict[str, Any]) -> None:
    """Write the log unless the right one is there. A wrong digest means a changed generator."""
    def digest(data: bytes) -> str:
        return hashlib.sha256(data).hexdigest()

    if path.is_file() and digest(path.read_bytes()) == manifest["log_sha256"]:
        return
    data = load_generator().generate()
    if len(data) != manifest["log_bytes"] or digest(data) != manifest["log_sha256"]:
        raise SystemExit("The generated log does not match the size and digest in the manifest.")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)


def version_of(program: str) -> str:
    return showcase.output_of([program, "--version"]).splitlines()[0]


def visual_blood(log: Path, needle: str, manifest: dict[str, Any], vb: Path = showcase.VB) -> Tool:
    return Tool("vbgrep", "vbgrep.bas", version_of(str(vb)), (
        str(vb), "run", str(CASE_DIR / manifest["module"]),
        "--entry", manifest["entry"], "--arg-file", str(log), "--arg", needle,
        "--max-storage-bytes", str(manifest["max_storage_bytes"]),
    ))


def find_rivals(log: Path, needle: str, manifest: dict[str, Any]) -> list[Tool]:
    """Python, and the two native tools when they are installed."""
    python = os.path.realpath(sys.executable)
    script = str(CASE_DIR / manifest["python_script"])
    rivals = [Tool("cpython", "vbgrep.py", version_of(python), (python, script, str(log), needle))]
    if grep := shutil.which("grep"):
        rivals.append(Tool("grep", "GNU grep -F -c", version_of(grep), (grep, "-F", "-c", "-e", needle, str(log))))
    if rg := shutil.which("rg"):
        rivals.append(Tool("rg", "rg -F -c", version_of(rg), (rg, "--no-config", "-F", "-c", "-e", needle, str(log))))
    return rivals


def compare(candidate: Tool, rival: Tool, manifest: dict[str, Any], args: argparse.Namespace) -> dict[str, Any]:
    environment = f"linux-{platform.machine()}-same-host"

    def runner(tool: Tool) -> bench_runner.RunnerFn:
        return bench_runner.make_subprocess_runner(
            list(tool.command), expected_type=manifest["expected_type"], timeout_s=args.timeout
        )

    receipt = bench_runner.run_benchmark(
        case_id=manifest["id"],
        reference_runner=runner(rival),
        candidate_runner=runner(candidate),
        expected_checksum=manifest["expected_checksum"],
        expected_type=manifest["expected_type"],
        n=manifest["n"],
        rounds=manifest["rounds"],
        reference_env=environment,
        candidate_env=environment,
        reference_version=rival.version,
        candidate_version=candidate.version,
        pairs=args.pairs,
        seed=args.seed,
        practical_threshold_pct=manifest["practical_threshold_pct"],
        manifest_sha256=bench_runner.sha256_file(CASE_DIR / "manifest.json"),
    )
    receipt["rival"] = rival.key
    return receipt


def render_markdown(receipt: dict[str, Any]) -> str:
    """The summary table. Every comparison gets a row, whatever its verdict or status is."""
    tools = {t["key"]: t for t in receipt["tools"]}
    lines = [
        "| Rival | vbgrep.bas | Rival time | Ratio (95% interval) | vbgrep.bas is |",
        "|---|---:|---:|---:|---|",
    ]
    for r in receipt["comparisons"]:
        label = tools[r["rival"]]["label"]
        if r["summary"] is None:
            lines.append(f"| {label} | - | - | - | Invalid: {r['status']} |")
            continue
        s = r["summary"]
        lines.append(
            f"| {label} | {s['candidate']['median_ms']:.1f} ms | {s['reference']['median_ms']:.1f} ms | "
            f"{s['median_paired_ratio']:.2f} ({s['ratio_ci95_low']:.2f} to {s['ratio_ci95_high']:.2f}) | {r['verdict']} |"
        )
    lines += ["", "| Program | Peak memory | Version |", "|---|---:|---|"]
    for tool in receipt["tools"]:
        rss = receipt["peak_rss"][tool["key"]]
        lines.append(f"| {tool['label']} | {showcase.mib(rss['median']) if rss else 'not measured'} | {tool['version']} |")
    lines += [
        "",
        f"All programs count {receipt['matches']} matching lines in {receipt['log']['bytes']:,} bytes.",
        "Times are medians of whole processes, startup included, with the log in the page cache.",
        "A ratio above 1 favors vbgrep.bas.",
    ]
    load, cpus = receipt["environment"]["load_average_before"][0], receipt["environment"]["online_cpus"]
    if load > cpus / 2:
        lines.append(f"The machine was busy: load {load:.1f} on {cpus} CPUs. Repeat on a quiet machine before you publish.")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Compare vbgrep.bas with Python, GNU grep and ripgrep.")
    parser.add_argument("--pairs", type=int, default=bench_runner.DEFAULT_PAIRS, help="ABBA pairs for each comparison.")
    parser.add_argument("--seed", type=int, default=bench_runner.DEFAULT_SEED, help="Seed for the bootstrap interval.")
    parser.add_argument("--timeout", type=float, default=60.0, help="Seconds before one process counts as failed.")
    parser.add_argument("--cpus", type=showcase.parse_cpus, help="CPU list. The default is every CPU of the fastest kind.")
    parser.add_argument("--log", type=Path, default=CAPTURES / "log50m.txt", help="Where the generated log is kept.")
    parser.add_argument("--skip-build", action="store_true", help="Use the target/vb-opt that is already there.")
    parser.add_argument("--out", type=Path, help="Receipt path. The default is under tests/captures/.")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if platform.system() != "Linux":
        print("This runner needs Linux.", file=sys.stderr)
        return 2
    manifest = load_manifest()
    if not args.skip_build:
        showcase.VB.parent.mkdir(exist_ok=True)
        subprocess.run(BUILD, cwd=REPO_ROOT, check=True, stdout=sys.stderr)
    ensure_log(args.log, manifest)

    # Every program inherits this set and locale. grep is fastest in the C locale.
    os.sched_setaffinity(0, args.cpus or showcase.fastest_cpus())
    os.environ["LC_ALL"] = "C"
    candidate = visual_blood(args.log, manifest["needle"], manifest)
    rivals = find_rivals(args.log, manifest["needle"], manifest)
    started = datetime.now(timezone.utc)
    load_before = os.getloadavg()
    comparisons = []
    for rival in rivals:
        print(f"Measuring against {rival.label}", file=sys.stderr)
        comparisons.append(compare(candidate, rival, manifest, args))

    tools = [candidate, *rivals]
    paths = re.compile(rf"{re.escape(str(REPO_ROOT))}/|{re.escape(str(args.log.parent))}/")
    receipt = {
        "schema": 1,
        "kind": "vbgrep_benchmark",
        "created_at_utc": started.strftime("%Y-%m-%dT%H:%M:%SZ"),
        "source": {
            "revision": showcase.output_of(["git", "rev-parse", "HEAD"]),
            "modified": bool(showcase.output_of(["git", "status", "--porcelain"])),
            "module_sha256": bench_runner.sha256_file(CASE_DIR / manifest["module"]),
            "python_sha256": bench_runner.sha256_file(CASE_DIR / manifest["python_script"]),
            "vb_opt_sha256": bench_runner.sha256_file(showcase.VB),
        },
        "build": None if args.skip_build else [paths.sub("", part) for part in BUILD],
        "log": {"bytes": manifest["log_bytes"], "sha256": manifest["log_sha256"]},
        "matches": int(manifest["expected_checksum"]),
        "environment": {
            "kernel": platform.release(),
            "machine": platform.machine(),
            "cpu": showcase.cpu_model(),
            "online_cpus": os.cpu_count(),
            "pinned_cpus": sorted(os.sched_getaffinity(0)),
            "load_average_before": load_before,
            "load_average_after": os.getloadavg(),
        },
        "tools": [
            {"key": t.key, "label": t.label, "version": t.version, "command": [paths.sub("", part) for part in t.command]}
            for t in tools
        ],
        "peak_rss": {t.key: showcase.peak_rss_bytes(list(t.command)) for t in tools},
        "comparisons": comparisons,
    }
    out = args.out or CAPTURES / f"vbgrep-{started:%Y%m%dT%H%M%SZ}.json"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(receipt, indent=2) + "\n", encoding="utf-8")
    print(render_markdown(receipt))
    print(f"\nReceipt: {out}", file=sys.stderr)
    for r in comparisons:
        for error in r["errors"]:
            print(f"Against {r['rival']}: {error}", file=sys.stderr)
    return 0 if all(r["status"] == "ok" for r in comparisons) else 1


if __name__ == "__main__":
    raise SystemExit(main())
