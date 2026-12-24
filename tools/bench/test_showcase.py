#!/usr/bin/env python3
"""Tests for the portable benchmark cases and tools/bench/run_linux_showcase.py."""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

BENCH_DIR = Path(__file__).resolve().parent
if str(BENCH_DIR) not in sys.path:
    sys.path.insert(0, str(BENCH_DIR))

import bench_runner  # noqa: E402
import run_linux_showcase as showcase  # noqa: E402


def run(cmd: list[str]) -> str:
    return subprocess.run(cmd, capture_output=True, text=True, check=True, timeout=60).stdout


class TestCaseParity(unittest.TestCase):
    """Each language must print exactly the checksum in the manifest."""

    def check_engine(self, engine: showcase.Engine) -> None:
        for case_id in showcase.CASE_IDS:
            with self.subTest(case=case_id, engine=engine.key):
                case_dir, manifest = showcase.load_case(case_id)
                self.assertEqual(manifest["schema"], bench_runner.SCHEMA_VERSION)
                self.assertEqual(manifest["id"], case_id)
                self.assertEqual(run(engine.command(manifest, case_dir)), manifest["expected_checksum"] + "\n")

    def test_visual_blood(self) -> None:
        if not showcase.VB.is_file():
            if shutil.which("blood") is None:
                self.skipTest("target/vb-opt is missing and blood is not on PATH")
            showcase.VB.parent.mkdir(exist_ok=True)
            subprocess.run(showcase.BUILDS[0], cwd=showcase.REPO_ROOT, check=True, capture_output=True)
        self.check_engine(showcase.visual_blood())

    def test_rivals(self) -> None:
        rivals = showcase.find_rivals()
        if len(rivals) < 2:
            print("node is not installed, so only CPython is tested", file=sys.stderr)
        for engine in rivals:
            self.check_engine(engine)

    def test_scripts_match_the_smaller_checksums(self) -> None:
        for engine in showcase.find_rivals():
            for case_id in ("fib_recursive", "long_loop_sum"):
                with self.subTest(case=case_id, engine=engine.key):
                    case_dir, m = showcase.load_case(case_id)
                    cmd = engine.command(m, case_dir)
                    self.assertEqual(run([*cmd, str(m["n"]), "1"]), m["single_round_checksum"] + "\n")
                    self.assertEqual(run([*cmd, str(m["n"]), "0"]), m["zero_rounds_checksum"] + "\n")


def comparison(rival: str, ours_ms: float, theirs_ms: float, checksum: str = "70658252") -> dict:
    def runner(ms: float, text: str) -> bench_runner.RunnerFn:
        return lambda: bench_runner.SampleResult(int(ms * 1e6), text, "Long")

    receipt = bench_runner.run_benchmark(
        case_id="long_loop_sum",
        reference_runner=runner(theirs_ms, "70658252"),
        candidate_runner=runner(ours_ms, checksum),
        expected_checksum="70658252",
        pairs=4,
    )
    return {**receipt, "rival": rival}


def showcase_receipt(comparisons: list[dict], load: float = 0.5) -> dict:
    return {
        "engines": [{"key": k, "label": v} for k, v in
                    (("visualblood", "Visual Blood"), ("cpython", "CPython"), ("node", "Node.js"))],
        "comparisons": comparisons,
        "hello_peak_rss": {"visualblood": {"median": 2 * 2**20}, "cpython": {"median": 10 * 2**20}, "node": None},
        "footprint": {"vb_opt_bytes": 1234567, "wasm_bytes": 2000, "wasm_gzip9_bytes": 1000},
        "environment": {"load_average_before": (load, load, load), "online_cpus": 8},
    }


class TestSummary(unittest.TestCase):
    def test_wins_losses_and_ties_all_get_a_row(self) -> None:
        text = showcase.render_markdown(showcase_receipt([
            comparison("cpython", 300.0, 600.0),
            comparison("node", 300.0, 30.0),
            comparison("cpython", 300.0, 300.0),
        ]))
        self.assertIn("| long_loop_sum | CPython | 300.0 ms | 600.0 ms | 2.00 (2.00 to 2.00) | Faster |", text)
        self.assertIn("| long_loop_sum | Node.js | 300.0 ms | 30.0 ms | 0.10 (0.10 to 0.10) | Slower |", text)
        self.assertIn("| 1.00 (1.00 to 1.00) | Tie |", text)
        self.assertIn("startup weighs more: long_loop_sum against Node.js.", text)
        self.assertIn("| Node.js | not measured |", text)
        self.assertIn("| vb-opt | 1,234,567 |", text)

    def test_a_wrong_checksum_shows_no_time(self) -> None:
        text = showcase.render_markdown(showcase_receipt([comparison("cpython", 1.0, 600.0, checksum="1")]))
        self.assertIn("| long_loop_sum | CPython | - | - | - | Invalid: invalid_checksum |", text)
        self.assertNotIn("Faster |", text)

    def test_a_busy_machine_is_named(self) -> None:
        rows = [comparison("cpython", 300.0, 600.0)]
        self.assertNotIn("busy", showcase.render_markdown(showcase_receipt(rows)))
        self.assertIn("load 7.0 on 8 CPUs", showcase.render_markdown(showcase_receipt(rows, load=7.0)))


@unittest.skipUnless(sys.platform == "linux", "needs Linux")
class TestMeasurement(unittest.TestCase):
    def test_peak_memory_is_not_the_memory_of_this_process(self) -> None:
        if not os.access(showcase.GNU_TIME, os.X_OK):
            self.skipTest("GNU time is not installed")
        ballast = bytearray(b"x") * (100 * 2**20)
        rss = showcase.peak_rss_bytes(["true"], samples=1)
        self.assertLess(rss["median"], 20 * 2**20)
        del ballast

    def test_only_the_fastest_cpus_are_used(self) -> None:
        allowed = sorted(os.sched_getaffinity(0))
        with tempfile.TemporaryDirectory() as tmp:
            for cpu in allowed:
                folder = Path(tmp) / f"cpu{cpu}" / "cpufreq"
                folder.mkdir(parents=True)
                (folder / "cpuinfo_max_freq").write_text("3000\n" if cpu == allowed[-1] else "2000\n")
            self.assertEqual(showcase.fastest_cpus(Path(tmp)), {allowed[-1]})
            (folder / "cpuinfo_max_freq").unlink()
            self.assertEqual(showcase.fastest_cpus(Path(tmp)), set(allowed))

    def test_cpu_lists(self) -> None:
        self.assertEqual(showcase.parse_cpus("1,4-6"), {1, 4, 5, 6})


if __name__ == "__main__":
    unittest.main()
