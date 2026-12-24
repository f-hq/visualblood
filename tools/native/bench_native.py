#!/usr/bin/env python3
"""Compare programs built with `vb build` with the same programs in `vb run`, on Linux.

    tools/native/bench_native.py [--vb target/vb-opt] [--rounds 15] [CASE ...]

Every time is the wall time of a whole process, startup included. The two take turns, each round
in the other order, on one kind of processor core, and the median of the rounds counts. A case
whose output is not the expected one stops the comparison.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field
import os
from pathlib import Path
import statistics
import subprocess
import sys
import tempfile
import time

REPO_ROOT = Path(__file__).resolve().parents[2]
CASES = REPO_ROOT / "bench" / "cases"
sys.path.insert(0, str(CASES / "vbgrep"))

import gen_log  # noqa: E402

WINDOWS = REPO_ROOT / "bench" / "windows"
LOG = REPO_ROOT / "target" / "bench-native-log.txt"
LIMITS = ["--max-instructions", "100000000000", "--max-storage-bytes", "268435456"]


@dataclass(frozen=True)
class Case:
    sources: list[Path]
    entry: str
    expected: str
    arguments: list[str] = field(default_factory=list)


def grep_log() -> Path:
    """The generated log of the vbgrep case."""
    if not LOG.exists():
        LOG.parent.mkdir(exist_ok=True)
        LOG.write_bytes(gen_log.generate())
    return LOG


def cases() -> dict[str, Case]:
    grep = [CASES / "vbgrep" / "vbgrep.bas"]
    return {
        "fib_batch.bas": Case([CASES / "fib_recursive" / "fib_batch.bas", WINDOWS / "WindowsFib.bas"], "WindowsFib.FibBatch", "2029500"),
        "loop_sum.bas": Case([CASES / "long_loop_sum" / "loop_sum.bas", WINDOWS / "WindowsLoop.bas"], "WindowsLoop.LoopBatch", "70658252"),
        "ArrayWork.bas": Case([CASES / "array_byref" / "ArrayWork.bas", WINDOWS / "WindowsArrays.bas"], "WindowsArrays.ArrayBatch", "77220"),
        "TextTransforms.bas": Case([CASES / "text_transforms" / "TextTransforms.bas", WINDOWS / "WindowsText.bas"], "WindowsText.TextBatch", "924276"),
        "AccountWork.bas": Case(
            [CASES / "class_collection" / "AccountWork.bas", CASES / "class_collection" / "Account.cls", WINDOWS / "WindowsClasses.bas"],
            "WindowsClasses.ClassBatch", "435887",
        ),
        "vbgrep.bas": Case(grep, "CountMatches", "502", ["--arg-file", str(grep_log()), "--arg", gen_log.NEEDLE]),
    }


def pin() -> None:
    """Stay on the fastest cores, because a mixed processor has slow ones too."""
    speeds: dict[int, int] = {}
    for core in os.sched_getaffinity(0):
        try:
            speeds[core] = int(Path(f"/sys/devices/system/cpu/cpu{core}/cpufreq/cpuinfo_max_freq").read_text())
        except (OSError, ValueError):
            speeds[core] = 0
    fastest = max(speeds.values())
    os.sched_setaffinity(0, [core for core, speed in speeds.items() if speed >= fastest * 0.98])


def timed(command: list[str], expected: str) -> float:
    start = time.perf_counter()
    done = subprocess.run(command, cwd=REPO_ROOT, capture_output=True, text=True, check=False)
    seconds = time.perf_counter() - start
    if done.returncode != 0 or done.stdout.strip() != expected:
        raise RuntimeError(f"{' '.join(command[:3])}: exit {done.returncode}, {done.stdout[:80]!r} instead of {expected!r} {done.stderr[:300]}")
    return seconds * 1000


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("cases", nargs="*", metavar="CASE")
    parser.add_argument("--vb", type=Path, default=REPO_ROOT / "target" / "vb-opt")
    parser.add_argument("--rounds", type=int, default=15)
    args = parser.parse_args(argv)
    vb = str(args.vb.resolve())
    chosen = {name: case for name, case in cases().items() if not args.cases or name in args.cases}
    print(f"{'workload':<20}{'vb run':>12}{'vb build':>12}{'faster':>9}{'program':>12}")
    with tempfile.TemporaryDirectory(prefix="vb-bench-") as folder:
        for name, case in chosen.items():
            program = str(Path(folder) / name.removesuffix(".bas"))
            sources = [str(path) for path in case.sources]
            built = subprocess.run([vb, "build", *sources, "--entry", case.entry, "-o", program], cwd=REPO_ROOT, check=False, capture_output=True, text=True)
            if built.returncode != 0:
                raise RuntimeError(built.stderr.strip())
            commands = ([vb, "run", *sources, "--entry", case.entry, *case.arguments, *LIMITS], [program, *case.arguments, *LIMITS])
            times: tuple[list[float], list[float]] = ([], [])
            before = os.sched_getaffinity(0)
            pin()
            for round_number in range(args.rounds + 1):
                for which in (0, 1) if round_number % 2 else (1, 0):
                    spent = timed(commands[which], case.expected)
                    # The first round only warms the files.
                    if round_number:
                        times[which].append(spent)
            os.sched_setaffinity(0, before)
            run, native = (statistics.median(part) for part in times)
            print(f"{name:<20}{run:>9.1f} ms{native:>9.1f} ms{run / native:>8.2f}x{os.path.getsize(program) / 1000:>9.0f} KB", flush=True)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, RuntimeError, subprocess.SubprocessError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        raise SystemExit(2) from exc
