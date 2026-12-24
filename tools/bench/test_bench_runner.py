#!/usr/bin/env python3
"""Unit tests for tools/bench/bench_runner.py."""

from __future__ import annotations

import json
import sys
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
BENCH_DIR = Path(__file__).resolve().parent
if str(BENCH_DIR) not in sys.path:
    sys.path.insert(0, str(BENCH_DIR))

import bench_runner  # noqa: E402


MANIFEST_PATH = REPO_ROOT / "bench" / "cases" / "fib_recursive" / "manifest.json"


def _make_sequence_runner(durations_ns: list[int], checksum: str = "676500", value_type: str = "Long"):
    idx = 0

    def _run() -> bench_runner.SampleResult:
        nonlocal idx
        dur = durations_ns[idx % len(durations_ns)]
        idx += 1
        return bench_runner.SampleResult(elapsed_ns=dur, checksum=checksum, value_type=value_type)

    return _run


class TestBenchRunner(unittest.TestCase):
    def test_synthetic_equal_times_is_tie(self) -> None:
        # Small ±0.5% jitter around 10_000_000 ns (well inside ±5% equivalence band).
        ref_times = [10_000_000 + ((i % 5) - 2) * 20_000 for i in range(25)]
        cand_times = [10_000_000 + (((i + 2) % 5) - 2) * 20_000 for i in range(25)]

        receipt = bench_runner.run_benchmark(
            case_id="fib_recursive",
            reference_runner=_make_sequence_runner(ref_times),
            candidate_runner=_make_sequence_runner(cand_times),
            expected_checksum="676500",
            expected_type="Long",
            reference_env="linux-x86_64-synthetic",
            candidate_env="linux-x86_64-synthetic",
            reference_version="ref-synth-1",
            candidate_version="cand-synth-1",
            warmups=5,
            pairs=20,
            seed=12345,
        )

        self.assertEqual(receipt["schema"], 1)
        self.assertEqual(receipt["status"], "ok")
        self.assertEqual(receipt["verdict"], "Tie")
        summary = receipt["summary"]
        self.assertIsNotNone(summary)
        self.assertAlmostEqual(summary["median_paired_ratio"], 1.0, delta=0.01)
        self.assertEqual(summary["valid_pairs"], 20)
        self.assertEqual(len(receipt["raw_samples"]), 40)
        # Verify strict ABBA alternation: pair 0 ref_first, pair 1 cand_first, ...
        self.assertEqual(receipt["pairs"][0]["order"], "ref_first")
        self.assertEqual(receipt["pairs"][1]["order"], "cand_first")
        self.assertEqual(receipt["raw_samples"][0]["engine"], "reference")
        self.assertEqual(receipt["raw_samples"][1]["engine"], "candidate")
        self.assertEqual(receipt["raw_samples"][2]["engine"], "candidate")
        self.assertEqual(receipt["raw_samples"][3]["engine"], "reference")

    def test_synthetic_2x_speedup_is_faster(self) -> None:
        ref_times = [20_000_000 + ((i % 4) - 1) * 100_000 for i in range(25)]
        cand_times = [10_000_000 + ((i % 4) - 1) * 50_000 for i in range(25)]

        receipt = bench_runner.run_benchmark(
            case_id="fib_recursive",
            reference_runner=_make_sequence_runner(ref_times),
            candidate_runner=_make_sequence_runner(cand_times),
            expected_checksum="676500",
            expected_type="Long",
            reference_env="linux-x86_64-synthetic",
            candidate_env="linux-x86_64-synthetic",
            warmups=5,
            pairs=20,
            seed=99,
        )

        self.assertEqual(receipt["status"], "ok")
        self.assertEqual(receipt["verdict"], "Faster")
        summary = receipt["summary"]
        self.assertIsNotNone(summary)
        self.assertAlmostEqual(summary["median_paired_ratio"], 2.0, delta=0.05)
        self.assertGreater(summary["ratio_ci95_low"], 1.05)
        self.assertEqual(summary["bootstrap_seed"], 99)

    def test_wrong_checksum_refuses_speed_ratio(self) -> None:
        receipt = bench_runner.run_benchmark(
            case_id="fib_recursive",
            reference_runner=_make_sequence_runner([20_000_000], checksum="676500"),
            candidate_runner=_make_sequence_runner([10_000_000], checksum="676499"),
            expected_checksum="676500",
            expected_type="Long",
            reference_env="linux-x86_64-synthetic",
            candidate_env="linux-x86_64-synthetic",
            warmups=5,
            pairs=20,
        )

        self.assertEqual(receipt["status"], "invalid_checksum")
        self.assertIsNone(receipt["verdict"])
        self.assertIsNone(receipt["summary"])
        self.assertFalse(receipt["parity"]["matched"])
        self.assertEqual(receipt["raw_samples"], [])

    def test_mismatched_environment_refuses_speed_ratio(self) -> None:
        receipt = bench_runner.run_benchmark(
            case_id="fib_recursive",
            reference_runner=_make_sequence_runner([20_000_000]),
            candidate_runner=_make_sequence_runner([10_000_000]),
            expected_checksum="676500",
            expected_type="Long",
            reference_env="windows-x86_64-excel",
            candidate_env="linux-x86_64-vb",
            warmups=5,
            pairs=20,
        )

        self.assertEqual(receipt["status"], "mismatched_environment")
        self.assertIsNone(receipt["verdict"])
        self.assertIsNone(receipt["summary"])
        self.assertFalse(receipt["environment"]["matched"])
        self.assertEqual(receipt["raw_samples"], [])

    def test_inconclusive_when_ci_overlaps_boundary(self) -> None:
        # Ratios oscillate between 0.98 and 1.12 so the 95% CI straddles the 1.05 upper boundary.
        ref_times = [10_500_000] * 25
        cand_times = [9_400_000 if i % 2 == 0 else 10_700_000 for i in range(25)]

        receipt = bench_runner.run_benchmark(
            case_id="fib_recursive",
            reference_runner=_make_sequence_runner(ref_times),
            candidate_runner=_make_sequence_runner(cand_times),
            expected_checksum="676500",
            expected_type="Long",
            warmups=5,
            pairs=20,
            seed=7,
        )

        self.assertEqual(receipt["status"], "ok")
        self.assertEqual(receipt["verdict"], "Inconclusive")

    def test_warmup_minimum_enforced(self) -> None:
        with self.assertRaises(ValueError):
            bench_runner.run_benchmark(
                case_id="fib_recursive",
                reference_runner=_make_sequence_runner([10_000_000]),
                candidate_runner=_make_sequence_runner([10_000_000]),
                expected_checksum="676500",
                warmups=4,
                pairs=5,
            )

    def test_manifest_matches_requirements(self) -> None:
        manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
        self.assertEqual(manifest["schema"], 1)
        self.assertEqual(manifest["id"], "fib_recursive")
        self.assertEqual(manifest["n"], 20)
        self.assertEqual(manifest["rounds"], 100)
        self.assertEqual(manifest["expected_type"], "Long")
        self.assertEqual(manifest["expected_checksum"], "676500")
        self.assertEqual(manifest["practical_threshold_pct"], 5.0)


if __name__ == "__main__":
    unittest.main()
