#!/usr/bin/env python3
"""Unit tests for tools/bench/run_windows_native_bench.py using synthetic captures."""

from __future__ import annotations

import copy
from pathlib import Path
import sys
import unittest

BENCH_DIR = Path(__file__).resolve().parent
if str(BENCH_DIR) not in sys.path:
    sys.path.insert(0, str(BENCH_DIR))

import run_windows_native_bench as nb  # noqa: E402
import run_windows_r02 as r02  # noqa: E402

FREQUENCY = 10_000_000


def _proc(ms: float, output: str, mib: float = 5.0) -> dict:
    return {
        "start": 1000,
        "stop": 1000 + int(ms * 10_000),
        "output": f"{output}\n",
        "peak_working_set_bytes": int(mib * (1 << 20)),
    }


def _excel(ms: float, value: str) -> str:
    return f"5000|{5000 + int(ms * 10_000)}|Long|{value}"


def _make_capture(e_ms: float = 400.0, v_ms: float = 200.0, n_ms: float = 100.0) -> dict:
    config = {
        "warmups": 5,
        "pairs": 20,
        "launches": 10,
        "workloads": [{"id": w["id"], "expected": w["expected"]} for w in r02.WORKLOADS],
    }
    workloads = {}
    for w in r02.WORKLOADS:
        val = w["expected"]
        sample = {"excel": _excel(e_ms, val), "vm": _proc(v_ms, val), "native": _proc(n_ms, val)}
        workloads[w["id"]] = {
            "background_busy_percent_before": 3.0,
            "background_busy_percent_after": 4.0,
            "build_ms": 2500.0,
            "native_bytes": 400_000,
            "native_sha256": "0" * 64,
            "warmups": [copy.deepcopy(sample) for _ in range(5)],
            "pairs": [
                {"order": "excel-vm-native" if i % 2 == 0 else "native-vm-excel", **copy.deepcopy(sample)}
                for i in range(20)
            ],
            "vb_nothing": [_proc(15.0, "0") for _ in range(20)],
        }
    launch = {
        "order": "excel-vm-native",
        "excel": {**_proc(600.0, "", 180.0), "output": "main-returned"},
        "vm": _proc(20.0, "Hello, Visual Blood", 5.2),
        "native": _proc(5.0, "Hello, Visual Blood", 2.1),
    }
    return {
        "captured_at_utc": "2026-12-25T12:00:00Z",
        "timer_frequency_hz": FREQUENCY,
        "config": config,
        "workloads": workloads,
        "launches": [copy.deepcopy(launch) for _ in range(10)],
        "vb_program_bytes": 1_700_000,
        "hello_native": {"bytes": 373_760, "build_ms": 1800.0},
    }


class NativeBenchTests(unittest.TestCase):
    def test_summarize_and_render_ratios(self) -> None:
        cap = _make_capture(400.0, 200.0, 100.0)
        summary = nb.summarize(cap)
        fib = summary["workloads"]["fib_recursive"]
        self.assertAlmostEqual(fib["excel_over_vm"]["ratio"], 2.0)
        self.assertAlmostEqual(fib["excel_over_native"]["ratio"], 4.0)
        self.assertAlmostEqual(fib["vm_over_native"]["ratio"], 2.0)
        rendered = nb.render(cap)
        self.assertIn("4.00 (4.00-4.00)", rendered)
        self.assertIn("2.00 (2.00-2.00)", rendered)
        self.assertIn("hello.exe: 373760 bytes", rendered)

    def test_rejects_wrong_checksum_or_order(self) -> None:
        bad_native = _make_capture()
        bad_native["workloads"]["vbgrep"]["pairs"][0]["native"]["output"] = "501\n"
        with self.assertRaises(ValueError):
            nb.summarize(bad_native)

        bad_order = _make_capture()
        bad_order["workloads"]["fib_recursive"]["pairs"][1]["order"] = "excel-vm-native"
        with self.assertRaises(ValueError):
            nb.summarize(bad_order)

        bad_excel = _make_capture()
        bad_excel["workloads"]["array_byref"]["warmups"][0]["excel"] = "5000|6000|Double|77220"
        with self.assertRaises(ValueError):
            nb.summarize(bad_excel)


if __name__ == "__main__":
    unittest.main()
