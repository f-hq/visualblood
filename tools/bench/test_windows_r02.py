#!/usr/bin/env python3
"""Unit tests for tools/bench/run_windows_r02.py with made-up captures. No machine is used."""

from __future__ import annotations

import copy
from pathlib import Path
import sys
import tempfile
import unittest

BENCH_DIR = Path(__file__).resolve().parent
if str(BENCH_DIR) not in sys.path:
    sys.path.insert(0, str(BENCH_DIR))

import run_windows_r02 as r02  # noqa: E402

FREQUENCY = 10_000_000


def vb(ms: float, output: str) -> dict:
    return {"start": 1000, "stop": 1000 + int(ms * 10_000), "output": f"{output}\n", "peak_working_set_bytes": 4 << 20}


def excel(ms: float, value: str) -> str:
    return f"5000|{5000 + int(ms * 10_000)}|Long|{value}"


def capture(excel_time: float, vb_time: float, when: str = "2026-01-01T00:00:00Z") -> dict:
    config = {
        "warmups": 5,
        "pairs": 20,
        "launches": 10,
        "build_id": "b",
        "staged_sha256": {"vb.exe": "0"},
        "workloads": [{"id": w["id"], "expected": w["expected"]} for w in r02.WORKLOADS],
    }
    workloads = {}
    for workload in r02.WORKLOADS:
        value = workload["expected"]
        sample = {"excel": excel(excel_time, value), "vb": vb(vb_time, value)}
        workloads[workload["id"]] = {
            "background_busy_percent_before": 3.0,
            "background_busy_percent_after": 4.0,
            "warmups": [copy.deepcopy(sample) for _ in range(5)],
            "pairs": [{"first": "excel" if i % 2 == 0 else "vb", **copy.deepcopy(sample)} for i in range(20)],
            "vb_nothing": [vb(8, "0") for _ in range(20)],
        }
    launch = {"excel": {**vb(600, ""), "output": "main-returned"}, "vb": vb(8, "Hello, Visual Blood")}
    return {
        "captured_at_utc": when,
        "timer_frequency_hz": FREQUENCY,
        "config": config,
        "workloads": workloads,
        "launches": [copy.deepcopy(launch) for _ in range(10)],
        "office": {"excel_file_version": "16"},
        "environment": {"cpu": "x"},
        "vb_version": "v",
        "vb_program_bytes": 1,
    }


class SummaryTests(unittest.TestCase):
    def test_a_twofold_difference_and_its_direction(self) -> None:
        for times, ratio, verdict in (((400, 200), 2.0, "Faster"), ((200, 400), 0.5, "Slower"), ((200, 200), 1.0, "Tie")):
            result = r02.summarize(capture(*times))["workloads"]["fib_recursive"]
            self.assertAlmostEqual(result["ratio"], ratio)
            self.assertEqual(result["verdict"], verdict)
            self.assertAlmostEqual(result["excel_ms"]["median"], times[0])
            self.assertAlmostEqual(result["vb_nothing_ms"]["median"], 8)

    def test_a_wrong_answer_invalidates_the_session(self) -> None:
        for change in (
            lambda c: c["workloads"]["vbgrep"]["pairs"][7].update(excel=excel(200, "501")),
            lambda c: c["workloads"]["vbgrep"]["pairs"][7].update(vb=vb(200, "501")),
            lambda c: c["workloads"]["long_loop_sum"]["warmups"][0].update(vb=vb(200, "1")),
            lambda c: c["workloads"]["fib_recursive"]["pairs"][0].update(excel="5000|9000|Double|2029500"),
            lambda c: c["workloads"]["fib_recursive"]["pairs"][0].update(excel="5000|5000|Long|2029500"),
            lambda c: c["workloads"]["fib_recursive"]["pairs"].pop(),
            lambda c: c["workloads"]["fib_recursive"]["pairs"][1].update(first="excel"),
            lambda c: c["launches"][3]["excel"].update(output=""),
            lambda c: c["launches"].pop(),
            lambda c: [pair.update(vb=vb(150, "502")) for pair in c["workloads"]["vbgrep"]["pairs"]],
        ):
            broken = capture(400, 200)
            change(broken)
            with self.assertRaises(ValueError):
                r02.summarize(broken)

    def test_the_report_needs_two_sessions_of_the_same_files(self) -> None:
        first, second = capture(400, 200), capture(300, 200, "2026-01-01T01:00:00Z")
        text = r02.render([first, second])
        self.assertIn("2.00 (2.00 to 2.00) | Faster", text)
        self.assertIn("1.50 (1.50 to 1.50) | Faster", text)
        with self.assertRaises(ValueError):
            r02.render([first, first])
        second["config"]["staged_sha256"] = {"vb.exe": "1"}
        with self.assertRaises(ValueError):
            r02.render([first, second])


class StageTests(unittest.TestCase):
    def test_both_programs_get_the_same_sources(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            work = Path(folder)
            config = r02.stage(work)
            self.assertEqual(config["text_bytes"], 50_347_177 + 48_482_820)
            for workload in config["workloads"]:
                for name in workload["arguments"].split(" --entry ")[0].split()[1:]:
                    self.assertTrue(b"Attribute VB_Name" in (work / name).read_bytes(), name)
            self.assertTrue((work / "r02.xlsm").is_file() and (work / "hello.xlsm").is_file())


if __name__ == "__main__":
    unittest.main()
