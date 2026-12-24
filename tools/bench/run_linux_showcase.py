#!/usr/bin/env python3
"""Compare Visual Blood with CPython and Node.js on one Linux machine.

Every timing is the wall time of a whole process, startup included, because the `vb` command has
no timer around its program. The `hello_cold_start` rows show how much of that is startup.
These are cross-language results. They say nothing about speed relative to Microsoft VBA.

`bench_runner.py` does the paired ABBA timing, the checksum gate and the verdict. This script
builds the inputs, pins every engine to the same kind of CPU core, measures peak memory and size,
and writes one JSON receipt.
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import statistics
import subprocess
import sys
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import bench_runner

REPO_ROOT = Path(__file__).resolve().parents[2]
CASES_DIR = REPO_ROOT / "bench" / "cases"
CASE_IDS = ("fib_recursive", "long_loop_sum", "hello_cold_start")
VB = REPO_ROOT / "target" / "vb-opt"
WASM = REPO_ROOT / "target" / "visualblood.wasm"
BUILDS = (
    ["blood", "build", "cli.main", "--opt", "3", "--lto", "thin", "-o", str(VB)],
    ["blood", "build", "bindings/wasm", "--target", "wasm32-unknown", "--emit", "cdylib",
     "--opt", "3", "--lto", "thin", "-o", str(WASM)],
)
# The default budget is for untrusted code. This one is finite and well above both workloads.
MAX_INSTRUCTIONS = 1_000_000_000
GNU_TIME = "/usr/bin/time"
RSS_SAMPLES = 5
# Under this, startup and scheduling noise are a large part of the time (docs/PERFORMANCE.md).
MIN_WORKLOAD_MS = 200.0


@dataclass(frozen=True)
class Engine:
    key: str
    label: str
    version: str
    prefix: tuple[str, ...]
    source_field: str

    def command(self, manifest: dict[str, Any], case_dir: Path) -> list[str]:
        return [*self.prefix, str((case_dir / manifest[self.source_field]).resolve())]


def output_of(cmd: list[str]) -> str:
    return subprocess.run(cmd, capture_output=True, text=True, check=True, cwd=REPO_ROOT).stdout.strip()


def visual_blood() -> Engine:
    prefix = (str(VB), "run", "--max-instructions", str(MAX_INSTRUCTIONS))
    return Engine("visualblood", "Visual Blood", output_of([str(VB), "--version"]), prefix, "module")


def find_rivals() -> list[Engine]:
    """CPython, and Node.js when it is installed."""
    python = os.path.realpath(sys.executable)
    rivals = [Engine("cpython", "CPython", output_of([python, "--version"]), (python,), "python_script")]
    if node := shutil.which("node"):
        rivals.append(Engine("node", "Node.js", f"Node.js {output_of([node, '--version'])}", (node,), "node_script"))
    return rivals


def load_case(case_id: str) -> tuple[Path, dict[str, Any]]:
    case_dir = CASES_DIR / case_id
    return case_dir, json.loads((case_dir / "manifest.json").read_text(encoding="utf-8"))


def fastest_cpus(sysfs: Path = Path("/sys/devices/system/cpu")) -> set[int]:
    """The allowed CPUs with the highest clock limit, so that one engine never gets slower cores."""
    allowed = os.sched_getaffinity(0)
    speeds = {}
    for cpu in allowed:
        try:
            speeds[cpu] = int((sysfs / f"cpu{cpu}" / "cpufreq" / "cpuinfo_max_freq").read_text())
        except (OSError, ValueError):
            return allowed
    return {cpu for cpu, speed in speeds.items() if speed == max(speeds.values())}


def parse_cpus(text: str) -> set[int]:
    cpus: set[int] = set()
    for part in text.split(","):
        first, _, last = part.partition("-")
        cpus.update(range(int(first), int(last or first) + 1))
    return cpus


def peak_rss_bytes(cmd: list[str], samples: int = RSS_SAMPLES) -> dict[str, Any] | None:
    """Peak resident memory of `cmd`, or None without GNU time.

    `os.wait4` is wrong here: Linux counts the memory of this Python process, which the child
    shares until it starts the program. GNU time is a small parent, so it adds almost nothing.
    """
    if not os.access(GNU_TIME, os.X_OK):
        return None
    values = []
    for _ in range(samples):
        run = subprocess.run([GNU_TIME, "-f", "%M", *cmd], capture_output=True, text=True, check=True)
        values.append(int(run.stderr.strip().splitlines()[-1]) * 1024)
    return {"median": int(statistics.median(values)), "max": max(values), "samples": values}


def footprint() -> dict[str, int]:
    # The same command as tools/check-wasm.sh. Python's own compressor gives another size.
    packed = subprocess.run(["gzip", "-9", "-n", "-c", str(WASM)], capture_output=True, check=True).stdout
    return {
        "vb_opt_bytes": VB.stat().st_size,
        "wasm_bytes": WASM.stat().st_size,
        "wasm_gzip9_bytes": len(packed),
    }


def cpu_model() -> str:
    """CPU model names from lscpu, because /proc/cpuinfo has none on Arm."""
    try:
        text = output_of(["lscpu"])
    except (OSError, subprocess.CalledProcessError):
        return "unknown"
    return " + ".join(re.findall(r"^Model name:\s*(.+)$", text, re.MULTILINE)) or "unknown"


def compare(case_id: str, candidate: Engine, rival: Engine, args: argparse.Namespace) -> dict[str, Any]:
    """One paired benchmark. A ratio above 1 means that Visual Blood took less time."""
    case_dir, manifest = load_case(case_id)
    environment = f"linux-{platform.machine()}-same-host"

    def runner(engine: Engine) -> bench_runner.RunnerFn:
        return bench_runner.make_subprocess_runner(
            engine.command(manifest, case_dir),
            expected_type=manifest["expected_type"],
            timeout_s=args.timeout,
        )

    receipt = bench_runner.run_benchmark(
        case_id=case_id,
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
        manifest_sha256=bench_runner.sha256_file(case_dir / "manifest.json"),
    )
    receipt["rival"] = rival.key
    receipt["source_sha256"] = {
        engine.key: bench_runner.sha256_file(case_dir / manifest[engine.source_field])
        for engine in (candidate, rival)
    }
    return receipt


def mib(value: int) -> str:
    return f"{value / 2**20:.1f} MiB"


def render_markdown(receipt: dict[str, Any]) -> str:
    """The summary table. Every comparison gets a row, whatever its verdict or status is."""
    labels = {e["key"]: e["label"] for e in receipt["engines"]}
    lines = [
        "| Workload | Rival | Visual Blood | Rival time | Ratio (95% interval) | Visual Blood is |",
        "|---|---|---:|---:|---:|---|",
    ]
    short = []
    for r in receipt["comparisons"]:
        case_id, rival = r["case"]["id"], labels[r["rival"]]
        if r["summary"] is None:
            lines.append(f"| {case_id} | {rival} | - | - | - | Invalid: {r['status']} |")
            continue
        s = r["summary"]
        ours, theirs = s["candidate"]["median_ms"], s["reference"]["median_ms"]
        lines.append(
            f"| {case_id} | {rival} | {ours:.1f} ms | {theirs:.1f} ms | {s['median_paired_ratio']:.2f} "
            f"({s['ratio_ci95_low']:.2f} to {s['ratio_ci95_high']:.2f}) | {r['verdict']} |"
        )
        if case_id != "hello_cold_start" and min(ours, theirs) < MIN_WORKLOAD_MS:
            short.append(f"{case_id} against {rival}")

    lines += ["", "| Peak memory for one printed line | Median |", "|---|---:|"]
    for engine in receipt["engines"]:
        rss = receipt["hello_peak_rss"][engine["key"]]
        lines.append(f"| {engine['label']} | {mib(rss['median']) if rss else 'not measured'} |")

    size = receipt["footprint"]
    lines += [
        "", "| Visual Blood file | Bytes |", "|---|---:|",
        f"| vb-opt | {size['vb_opt_bytes']:,} |",
        f"| visualblood.wasm | {size['wasm_bytes']:,} |",
        f"| visualblood.wasm, gzip -9 | {size['wasm_gzip9_bytes']:,} |",
        "",
        "Times are medians of whole processes, startup included. A ratio above 1 favors Visual Blood.",
        "Python and Node.js integers do not check for 32-bit overflow. VBA Long arithmetic does.",
    ]
    if short:
        lines.append(f"Faster side below {MIN_WORKLOAD_MS:.0f} ms, so startup weighs more: {', '.join(short)}.")
    load, cpus = receipt["environment"]["load_average_before"][0], receipt["environment"]["online_cpus"]
    if load > cpus / 2:
        lines.append(f"The machine was busy: load {load:.1f} on {cpus} CPUs. Repeat on a quiet machine before you publish.")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Compare Visual Blood with CPython and Node.js on this machine.")
    parser.add_argument("--pairs", type=int, default=bench_runner.DEFAULT_PAIRS, help="ABBA pairs for each comparison.")
    parser.add_argument("--seed", type=int, default=bench_runner.DEFAULT_SEED, help="Seed for the bootstrap interval.")
    parser.add_argument("--timeout", type=float, default=60.0, help="Seconds before one process counts as failed.")
    parser.add_argument("--cpus", type=parse_cpus, help="CPU list such as 4-7. The default is every CPU of the fastest kind.")
    parser.add_argument("--skip-build", action="store_true", help="Use the files that are already in target/.")
    parser.add_argument("--out", type=Path, help="Receipt path. The default is under tests/captures/.")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if platform.system() != "Linux":
        print("This runner needs Linux.", file=sys.stderr)
        return 2
    if not args.skip_build:
        (REPO_ROOT / "target").mkdir(exist_ok=True)
        for build in BUILDS:
            subprocess.run(build, cwd=REPO_ROOT, check=True, stdout=sys.stderr)
    for path in (VB, WASM):
        if not path.is_file():
            print(f"Missing {path.relative_to(REPO_ROOT)}. Run without --skip-build.", file=sys.stderr)
            return 2

    # Every engine inherits this set.
    os.sched_setaffinity(0, args.cpus or fastest_cpus())
    engines = [visual_blood(), *find_rivals()]
    started = datetime.now(timezone.utc)
    load_before = os.getloadavg()

    comparisons = []
    for case_id in CASE_IDS:
        for rival in engines[1:]:
            print(f"Measuring {case_id} against {rival.label}", file=sys.stderr)
            comparisons.append(compare(case_id, engines[0], rival, args))
    hello_dir, hello = load_case("hello_cold_start")
    receipt = {
        "schema": 1,
        "kind": "linux_showcase",
        "created_at_utc": started.strftime("%Y-%m-%dT%H:%M:%SZ"),
        "source": {
            "revision": output_of(["git", "rev-parse", "HEAD"]),
            "modified": bool(output_of(["git", "status", "--porcelain"])),
        },
        "builds": {
            "ran": not args.skip_build,
            "commands": [[part.replace(f"{REPO_ROOT}/", "") for part in build] for build in BUILDS],
            "vb_opt_sha256": bench_runner.sha256_file(VB),
            "wasm_sha256": bench_runner.sha256_file(WASM),
        },
        "environment": {
            "kernel": platform.release(),
            "machine": platform.machine(),
            "cpu": cpu_model(),
            "online_cpus": os.cpu_count(),
            "pinned_cpus": sorted(os.sched_getaffinity(0)),
            "load_average_before": load_before,
            "load_average_after": os.getloadavg(),
        },
        "max_instructions": MAX_INSTRUCTIONS,
        "engines": [{"key": e.key, "label": e.label, "version": e.version} for e in engines],
        "comparisons": comparisons,
        "hello_peak_rss": {e.key: peak_rss_bytes(e.command(hello, hello_dir)) for e in engines},
        "footprint": footprint(),
    }

    out = args.out or REPO_ROOT / "tests" / "captures" / f"linux-showcase-{started:%Y%m%dT%H%M%SZ}.json"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(receipt, indent=2) + "\n", encoding="utf-8")
    print(render_markdown(receipt))
    print(f"\nReceipt: {out}", file=sys.stderr)

    for r in comparisons:
        for error in r["errors"]:
            print(f"{r['case']['id']} against {r['rival']}: {error}", file=sys.stderr)
    return 0 if all(r["status"] == "ok" for r in comparisons) else 1


if __name__ == "__main__":
    raise SystemExit(main())
