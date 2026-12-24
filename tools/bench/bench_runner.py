#!/usr/bin/env python3
"""ABBA paired benchmark runner with parity gate and seeded bootstrap CI.

Implements the Visual Blood measurement protocol from docs/PERFORMANCE.md:
- Mandatory untimed checksum/type parity check and environment-label check
  before running timed samples (refuses to emit a speed ratio on failure).
- ABBA alternating paired samples (warmups >= 5, configurable pairs, default 20).
- Median, IQR, per-pair ratio (reference / candidate), median paired ratio,
  seeded 95% bootstrap confidence interval over whole pairs, and honest verdict
  (Faster, Slower, Tie, Inconclusive) against the practical equivalence band.
- Schema-1 JSON receipt with raw samples, seed, versions, and verdict.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import platform
import random
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

SCHEMA_VERSION = 1
DEFAULT_WARMUPS = 5
DEFAULT_PAIRS = 20
DEFAULT_SEED = 20261224
DEFAULT_BOOTSTRAP_ITERS = 2000
DEFAULT_THRESHOLD_PCT = 5.0
TIMER_FREQ_HZ = 1_000_000_000


@dataclass(frozen=True)
class SampleResult:
    """Result of one engine invocation (timed or untimed parity check)."""

    elapsed_ns: int
    checksum: str
    value_type: str
    ok: bool = True
    error: str | None = None
    timer_frequency_hz: int = TIMER_FREQ_HZ


RunnerFn = Callable[[], SampleResult]


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def percentile(sorted_values: list[float], p: float) -> float:
    """Linearly interpolated percentile for p in [0.0, 100.0]."""
    if not sorted_values:
        raise ValueError("Cannot compute percentile of empty sequence.")
    if len(sorted_values) == 1:
        return float(sorted_values[0])
    rank = (p / 100.0) * (len(sorted_values) - 1)
    lo = math.floor(rank)
    hi = math.ceil(rank)
    if lo == hi:
        return float(sorted_values[lo])
    weight = rank - lo
    return float(sorted_values[lo] * (1.0 - weight) + sorted_values[hi] * weight)


def median(values: list[float]) -> float:
    return percentile(sorted(values), 50.0)


def summarize_durations(durations_ns: list[int], rounds: int) -> dict[str, float]:
    sorted_vals = sorted(float(v) for v in durations_ns)
    q1 = percentile(sorted_vals, 25.0)
    med = percentile(sorted_vals, 50.0)
    q3 = percentile(sorted_vals, 75.0)
    mean = sum(sorted_vals) / len(sorted_vals)
    denom = float(max(rounds, 1))
    return {
        "median_ns": med,
        "median_ms": med / 1_000_000.0,
        "median_per_round_ns": med / denom,
        "q1_ns": q1,
        "q3_ns": q3,
        "iqr_ns": q3 - q1,
        "iqr_per_round_ns": (q3 - q1) / denom,
        "mean_ns": mean,
        "min_ns": sorted_vals[0],
        "max_ns": sorted_vals[-1],
    }


def bootstrap_median_ci(
    ratios: list[float],
    *,
    seed: int,
    iterations: int = DEFAULT_BOOTSTRAP_ITERS,
    alpha: float = 0.05,
) -> tuple[float, float]:
    """Seeded 95% percentile bootstrap CI for the median paired ratio."""
    if not ratios:
        raise ValueError("Cannot bootstrap empty ratios.")
    rng = random.Random(seed)
    n = len(ratios)
    boot_medians: list[float] = []
    for _ in range(iterations):
        sample = [ratios[rng.randrange(n)] for _ in range(n)]
        boot_medians.append(median(sample))
    boot_medians.sort()
    low_pct = (alpha / 2.0) * 100.0
    high_pct = (1.0 - alpha / 2.0) * 100.0
    return percentile(boot_medians, low_pct), percentile(boot_medians, high_pct)


def equivalence_band(threshold_pct: float) -> tuple[float, float]:
    """Symmetric multiplicative equivalence band for ratio = reference / candidate."""
    if threshold_pct < 0.0:
        raise ValueError("practical_threshold_pct must be non-negative.")
    t = threshold_pct / 100.0
    upper = 1.0 + t
    lower = 1.0 / upper
    return lower, upper


def classify_verdict(ci_low: float, ci_high: float, lower: float, upper: float) -> str:
    """Classify the benchmark verdict against the equivalence band."""
    if ci_low >= upper:
        return "Faster"
    if ci_high <= lower:
        return "Slower"
    if ci_low >= lower and ci_high <= upper:
        return "Tie"
    return "Inconclusive"


def _abba_order_for_pair(pair_index: int) -> tuple[str, tuple[str, str]]:
    """Return ABBA pair order: AB, BA, AB, BA -> global sequence A,B,B,A,..."""
    if pair_index % 2 == 0:
        return "ref_first", ("reference", "candidate")
    return "cand_first", ("candidate", "reference")


def make_subprocess_runner(
    cmd: list[str],
    *,
    expected_type: str,
    timeout_s: float = 60.0,
) -> RunnerFn:
    """Wrap a command as a timed RunnerFn capturing stdout as the checksum."""

    def _run() -> SampleResult:
        start = time.perf_counter_ns()
        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                timeout=timeout_s,
                check=False,
            )
            elapsed = time.perf_counter_ns() - start
        except subprocess.TimeoutExpired:
            elapsed = time.perf_counter_ns() - start
            return SampleResult(
                elapsed_ns=elapsed,
                checksum="",
                value_type="Timeout",
                ok=False,
                error=f"Command timed out after {timeout_s}s: {cmd!r}",
            )
        except OSError as exc:
            elapsed = time.perf_counter_ns() - start
            return SampleResult(
                elapsed_ns=elapsed,
                checksum="",
                value_type="OSError",
                ok=False,
                error=f"Failed to execute {cmd!r}: {exc}",
            )

        if proc.returncode != 0:
            return SampleResult(
                elapsed_ns=elapsed,
                checksum=proc.stdout.strip(),
                value_type="Error",
                ok=False,
                error=f"Non-zero exit code {proc.returncode}: {proc.stderr.strip()}",
            )

        return SampleResult(
            elapsed_ns=elapsed,
            checksum=proc.stdout.strip(),
            value_type=expected_type,
            ok=True,
        )

    return _run


def run_benchmark(
    *,
    case_id: str,
    reference_runner: RunnerFn,
    candidate_runner: RunnerFn,
    expected_checksum: str,
    expected_type: str = "Long",
    n: int = 20,
    rounds: int = 100,
    reference_env: str = "local",
    candidate_env: str = "local",
    reference_version: str = "unknown",
    candidate_version: str = "unknown",
    warmups: int = DEFAULT_WARMUPS,
    pairs: int = DEFAULT_PAIRS,
    seed: int = DEFAULT_SEED,
    bootstrap_iterations: int = DEFAULT_BOOTSTRAP_ITERS,
    practical_threshold_pct: float = DEFAULT_THRESHOLD_PCT,
    manifest_sha256: str | None = None,
) -> dict[str, Any]:
    """Execute parity gate, ABBA paired timings, and statistical analysis."""
    if warmups < DEFAULT_WARMUPS:
        raise ValueError(f"warmups must be >= {DEFAULT_WARMUPS}, got {warmups}.")
    if pairs < 1:
        raise ValueError(f"pairs must be >= 1, got {pairs}.")

    eq_low, eq_high = equivalence_band(practical_threshold_pct)
    created_at = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    receipt: dict[str, Any] = {
        "schema": SCHEMA_VERSION,
        "kind": "benchmark_receipt",
        "status": "ok",
        "verdict": None,
        "case": {
            "id": case_id,
            "n": n,
            "rounds": rounds,
            "expected_type": expected_type,
            "expected_checksum": str(expected_checksum),
            "manifest_sha256": manifest_sha256,
        },
        "environment": {
            "reference": reference_env,
            "candidate": candidate_env,
            "matched": reference_env == candidate_env,
            "host": {
                "system": platform.system(),
                "machine": platform.machine(),
                "python_version": platform.python_version(),
            },
        },
        "versions": {
            "reference": reference_version,
            "candidate": candidate_version,
            "runner": "tools/bench/bench_runner.py",
        },
        "protocol": {
            "order": "ABBA",
            "warmups": warmups,
            "pairs": pairs,
            "seed": seed,
            "bootstrap_iterations": bootstrap_iterations,
            "timer_frequency_hz": TIMER_FREQ_HZ,
            "practical_threshold_pct": practical_threshold_pct,
            "equivalence_band": {
                "lower": eq_low,
                "upper": eq_high,
                "threshold_pct": practical_threshold_pct,
            },
        },
        "parity": {
            "checked": False,
            "reference_checksum": None,
            "candidate_checksum": None,
            "reference_type": None,
            "candidate_type": None,
            "matched": False,
        },
        "summary": None,
        "pairs": [],
        "raw_samples": [],
        "errors": [],
        "created_at_utc": created_at,
    }

    # Gate 1: Environment labels must match strictly (never divide across OS/hosts).
    if reference_env != candidate_env:
        receipt["status"] = "mismatched_environment"
        receipt["errors"].append(
            f"Refusing to compute speed ratio across mismatched environments: "
            f"reference='{reference_env}' vs candidate='{candidate_env}'."
        )
        return receipt

    # Gate 2: Untimed parity check for both engines before warming or timing.
    expected_str = str(expected_checksum)
    ref_check = reference_runner()
    cand_check = candidate_runner()
    receipt["parity"] = {
        "checked": True,
        "reference_checksum": ref_check.checksum,
        "candidate_checksum": cand_check.checksum,
        "reference_type": ref_check.value_type,
        "candidate_type": cand_check.value_type,
        "reference_ok": ref_check.ok,
        "candidate_ok": cand_check.ok,
        "matched": (
            ref_check.ok
            and cand_check.ok
            and ref_check.checksum == expected_str
            and cand_check.checksum == expected_str
            and ref_check.value_type == expected_type
            and cand_check.value_type == expected_type
        ),
    }

    if not ref_check.ok:
        receipt["status"] = "invalid_checksum"
        receipt["errors"].append(f"Reference parity check failed: {ref_check.error or ref_check.checksum}")
    elif ref_check.checksum != expected_str or ref_check.value_type != expected_type:
        receipt["status"] = "invalid_checksum"
        receipt["errors"].append(
            f"Reference parity mismatch: expected {expected_type} {expected_str!r}, "
            f"got {ref_check.value_type} {ref_check.checksum!r}."
        )

    if not cand_check.ok:
        receipt["status"] = "invalid_checksum"
        receipt["errors"].append(f"Candidate parity check failed: {cand_check.error or cand_check.checksum}")
    elif cand_check.checksum != expected_str or cand_check.value_type != expected_type:
        receipt["status"] = "invalid_checksum"
        receipt["errors"].append(
            f"Candidate parity mismatch: expected {expected_type} {expected_str!r}, "
            f"got {cand_check.value_type} {cand_check.checksum!r}."
        )

    if not receipt["parity"]["matched"]:
        return receipt

    # Warmups (untimed; still validate checksums).
    for _ in range(warmups):
        w_ref = reference_runner()
        w_cand = candidate_runner()
        if not w_ref.ok or w_ref.checksum != expected_str or w_ref.value_type != expected_type:
            receipt["status"] = "invalid_checksum"
            receipt["errors"].append(
                f"Reference warmup failed parity: {w_ref.value_type} {w_ref.checksum!r} (expected {expected_type} {expected_str!r})."
            )
            return receipt
        if not w_cand.ok or w_cand.checksum != expected_str or w_cand.value_type != expected_type:
            receipt["status"] = "invalid_checksum"
            receipt["errors"].append(
                f"Candidate warmup failed parity: {w_cand.value_type} {w_cand.checksum!r} (expected {expected_type} {expected_str!r})."
            )
            return receipt

    # ABBA alternating paired samples.
    runners: dict[str, RunnerFn] = {
        "reference": reference_runner,
        "candidate": candidate_runner,
    }
    valid_ref_ns: list[int] = []
    valid_cand_ns: list[int] = []
    pair_ratios: list[float] = []
    parity_failed = False

    for pair_idx in range(pairs):
        order_label, sequence = _abba_order_for_pair(pair_idx)
        results: dict[str, SampleResult] = {}

        for pos, engine in enumerate(sequence):
            sample = runners[engine]()
            results[engine] = sample
            valid = (
                sample.ok
                and sample.checksum == expected_str
                and sample.value_type == expected_type
            )
            receipt["raw_samples"].append({
                "pair_index": pair_idx,
                "order": order_label,
                "position": pos,
                "engine": engine,
                "elapsed_ns": sample.elapsed_ns,
                "timer_frequency_hz": sample.timer_frequency_hz,
                "duration_per_round_ns": sample.elapsed_ns / float(max(rounds, 1)),
                "checksum": sample.checksum,
                "value_type": sample.value_type,
                "ok": sample.ok,
                "valid": valid,
                "error": sample.error,
            })
            if not valid:
                parity_failed = True
                receipt["errors"].append(
                    f"Pair {pair_idx} {engine} failed parity/execution: "
                    f"{sample.error or f'{sample.value_type} {sample.checksum!r}'}"
                )

        ref_s = results["reference"]
        cand_s = results["candidate"]
        pair_valid = (
            ref_s.ok
            and cand_s.ok
            and ref_s.checksum == expected_str
            and cand_s.checksum == expected_str
            and ref_s.value_type == expected_type
            and cand_s.value_type == expected_type
        )
        pair_entry: dict[str, Any] = {
            "pair_index": pair_idx,
            "order": order_label,
            "reference_ns": ref_s.elapsed_ns,
            "candidate_ns": cand_s.elapsed_ns,
            "reference_checksum": ref_s.checksum,
            "candidate_checksum": cand_s.checksum,
            "valid": pair_valid,
            "ratio": None,
        }
        if pair_valid:
            if cand_s.elapsed_ns <= 0 or ref_s.elapsed_ns <= 0:
                parity_failed = True
                pair_entry["valid"] = False
                receipt["errors"].append(
                    f"Pair {pair_idx} recorded non-positive duration "
                    f"(reference_ns={ref_s.elapsed_ns}, candidate_ns={cand_s.elapsed_ns})."
                )
            else:
                ratio = float(ref_s.elapsed_ns) / float(cand_s.elapsed_ns)
                pair_entry["ratio"] = ratio
                valid_ref_ns.append(ref_s.elapsed_ns)
                valid_cand_ns.append(cand_s.elapsed_ns)
                pair_ratios.append(ratio)
        receipt["pairs"].append(pair_entry)

    if parity_failed or len(pair_ratios) == 0:
        receipt["status"] = "invalid_checksum"
        receipt["verdict"] = None
        receipt["summary"] = None
        # Ensure no ratio leaks from any pair when checksum verification fails.
        for pair_entry in receipt["pairs"]:
            pair_entry["ratio"] = None
        return receipt

    med_ratio = median(pair_ratios)
    ci_low, ci_high = bootstrap_median_ci(
        pair_ratios,
        seed=seed,
        iterations=bootstrap_iterations,
    )
    verdict = classify_verdict(ci_low, ci_high, eq_low, eq_high)

    receipt["verdict"] = verdict
    receipt["summary"] = {
        "valid_pairs": len(pair_ratios),
        "reference": summarize_durations(valid_ref_ns, rounds),
        "candidate": summarize_durations(valid_cand_ns, rounds),
        "median_paired_ratio": med_ratio,
        "ratio_ci95_low": ci_low,
        "ratio_ci95_high": ci_high,
        "bootstrap_seed": seed,
        "bootstrap_iterations": bootstrap_iterations,
        "equivalence_band": {
            "lower": eq_low,
            "upper": eq_high,
            "threshold_pct": practical_threshold_pct,
        },
        "note": "ratio = reference / candidate (> 1.0 favors candidate)",
    }
    return receipt


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Run ABBA paired benchmarks with parity gate and seeded 95% bootstrap CI."
    )
    parser.add_argument("--manifest", type=Path, required=True, help="Benchmark case manifest.json (schema 1).")
    parser.add_argument("--reference-cmd", required=True, help="Command to execute reference engine (shell-free list via shlex.split).")
    parser.add_argument("--candidate-cmd", required=True, help="Command to execute candidate engine (shell-free list via shlex.split).")
    parser.add_argument("--reference-env", default="local", help="Environment label for reference run.")
    parser.add_argument("--candidate-env", default="local", help="Environment label for candidate run.")
    parser.add_argument("--reference-version", default="unknown", help="Version string for reference engine.")
    parser.add_argument("--candidate-version", default="unknown", help="Version string for candidate engine.")
    parser.add_argument("--warmups", type=int, default=DEFAULT_WARMUPS, help=f"Untimed warmups per engine (>= {DEFAULT_WARMUPS}).")
    parser.add_argument("--pairs", type=int, default=DEFAULT_PAIRS, help=f"Number of ABBA pairs (default {DEFAULT_PAIRS}).")
    parser.add_argument("--seed", type=int, default=DEFAULT_SEED, help="RNG seed for bootstrap CI.")
    parser.add_argument("--bootstrap-iterations", type=int, default=DEFAULT_BOOTSTRAP_ITERS, help="Bootstrap resample count.")
    parser.add_argument("--threshold-pct", type=float, default=None, help="Override practical equivalence threshold percentage.")
    parser.add_argument("--timeout", type=float, default=60.0, help="Per-invocation timeout in seconds.")
    parser.add_argument("--out", type=Path, default=None, help="Optional path to write JSON receipt.")
    return parser


def main(argv: list[str] | None = None) -> int:
    import shlex

    parser = build_parser()
    args = parser.parse_args(argv)

    manifest = json.loads(args.manifest.read_text(encoding="utf-8"))
    if manifest.get("schema") != SCHEMA_VERSION:
        print(f"Unsupported manifest schema: {manifest.get('schema')!r}", file=sys.stderr)
        return 1

    expected_type = str(manifest["expected_type"])
    expected_checksum = str(manifest["expected_checksum"])
    threshold_pct = (
        args.threshold_pct
        if args.threshold_pct is not None
        else float(manifest.get("practical_threshold_pct", DEFAULT_THRESHOLD_PCT))
    )

    ref_cmd = shlex.split(args.reference_cmd)
    cand_cmd = shlex.split(args.candidate_cmd)

    receipt = run_benchmark(
        case_id=str(manifest["id"]),
        reference_runner=make_subprocess_runner(ref_cmd, expected_type=expected_type, timeout_s=args.timeout),
        candidate_runner=make_subprocess_runner(cand_cmd, expected_type=expected_type, timeout_s=args.timeout),
        expected_checksum=expected_checksum,
        expected_type=expected_type,
        n=int(manifest.get("n", 0)),
        rounds=int(manifest.get("rounds", 1)),
        reference_env=args.reference_env,
        candidate_env=args.candidate_env,
        reference_version=args.reference_version,
        candidate_version=args.candidate_version,
        warmups=args.warmups,
        pairs=args.pairs,
        seed=args.seed,
        bootstrap_iterations=args.bootstrap_iterations,
        practical_threshold_pct=threshold_pct,
        manifest_sha256=sha256_file(args.manifest),
    )

    payload = json.dumps(receipt, indent=2) + "\n"
    if args.out is not None:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(payload, encoding="utf-8")
    else:
        print(payload, end="")

    return 0 if receipt["status"] == "ok" else 1


if __name__ == "__main__":
    raise SystemExit(main())
