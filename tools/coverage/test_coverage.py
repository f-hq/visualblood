#!/usr/bin/env python3
"""Unit tests for Visual Blood's private coverage collector and HTML renderer."""

from __future__ import annotations

import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

COVERAGE_DIR = Path(__file__).resolve().parent
REPO_ROOT = COVERAGE_DIR.parents[1]
if str(COVERAGE_DIR) not in sys.path:
    sys.path.insert(0, str(COVERAGE_DIR))

import collect  # noqa: E402
import render  # noqa: E402


def _sample_payload(history: list[dict] | None = None) -> dict:
    return {
        "schema": 1,
        "meta": {"commit": "abc1234", "date": "2026-12-26", "subject": "Sample run"},
        "datasets": {
            "f-office-docm": {
                "visible": {
                    "total": 672,
                    "inspect_ok": 601,
                    "protected": 70,
                    "damaged": 1,
                    "unlocked": 602,
                    "pass_count": 388,
                    "check_standalone_pass": 217,
                    "check_host_pass": 388,
                    "unlocked_non_empty": 584,
                    "buckets": {
                        "fixable_vba_or_host": 116,
                        "protected_or_empty_or_damaged": 89,
                        "sandbox_os_io": 79,
                    },
                    "top_blockers": [
                        {"message": "VBA project is protected with a password or locked for viewing", "count": 70, "bucket": "protected_or_empty_or_damaged"},
                        {"message": "[parse/VB2911] statement 'Open' is not supported yet", "count": 27, "bucket": "sandbox_os_io"},
                        {"message": "[bind/VB2920] library name 'Dir' is not supported yet", "count": 23, "bucket": "sandbox_os_io"},
                        {"message": "file has no standard module", "count": 18, "bucket": "protected_or_empty_or_damaged"},
                        {"message": "[bind/VB2920] library name 'MonthName' is not supported yet", "count": 9, "bucket": "fixable_vba_or_host"},
                    ],
                },
                "validation": {
                    "total": 100,
                    "inspect_ok": 90,
                    "protected": 10,
                    "damaged": 0,
                    "unlocked": 90,
                    "pass_count": 60,
                    "check_standalone_pass": 30,
                    "check_host_pass": 60,
                    "unlocked_non_empty": 88,
                },
            },
            "f-office-xlsm": {
                "visible": {
                    "total": 285,
                    "inspect_ok": 241,
                    "protected": 44,
                    "damaged": 0,
                    "unlocked": 241,
                    "pass_count": 128,
                    "check_standalone_pass": 23,
                    "check_host_pass": 128,
                    "unlocked_non_empty": 241,
                    "buckets": {
                        "protected_or_empty_or_damaged": 44,
                        "fixable_vba_or_host": 80,
                        "sandbox_os_io": 33,
                    },
                    "top_blockers": [
                        {"message": "VBA project is protected with a password or locked for viewing", "count": 44, "bucket": "protected_or_empty_or_damaged"},
                        {"message": "[parse/VB2911] statement 'Open' is not supported yet", "count": 14, "bucket": "sandbox_os_io"},
                    ],
                },
            },
            "f-office-vba-source": {
                "visible": {
                    "total": 50,
                    "pass_count": 20,
                    "check_pass": 20,
                    "top_blockers": [],
                },
            },
        },
        "conformance": {
            "excel_vba71": {"pass_count": 187, "total": 187},
            "vbscript": {"pass_count": 29, "total": 29},
            "probes": {"pass_count": 12, "total": 12},
            "known_differences": 0,
        },
        "benchmarks": [
            {"name": "Fibonacci(20), 300 times", "excel_ms": "251.9 ms", "vm_speedup": "1.58x", "native_speedup": "5.71x"},
            {"name": "Cold start (hello.bas)", "excel_ms": "616.7 ms", "vm_speedup": "31.63x", "native_speedup": "31.76x"},
        ],
        "history": history if history is not None else [
            {
                "commit": "1111111",
                "date": "2026-12-24",
                "subject": "Older",
                "docm_pass": 340,
                "docm_total": 672,
                "docm_unlocked": 602,
                "xlsm_pass": 100,
                "xlsm_total": 285,
                "xlsm_unlocked": 241,
                "vba_source_pass": 15,
                "vba_source_total": 50,
            },
            {
                "commit": "2222222",
                "date": "2026-12-26",
                "subject": "Newer",
                "docm_pass": 388,
                "docm_total": 672,
                "docm_unlocked": 602,
                "xlsm_pass": 128,
                "xlsm_total": 285,
                "xlsm_unlocked": 241,
                "vba_source_pass": 20,
                "vba_source_total": 50,
            },
        ],
    }


class CoverageTests(unittest.TestCase):
    def test_sanitize_blocker_strips_paths_ids_filenames_and_urls(self) -> None:
        raw = (
            "/tmp/vb-coverage-123/4624877fd8a2af4b0396be240718ade90aad26713641a41ab3b46f744dc3e341.docm:12:4: "
            "[parse/VB2911] cannot read C:\\Users\\alice\\secret.docm from https://example.com/a/b "
            "at 0123456789abcdef01234567"
        )
        cleaned = collect.sanitize_blocker(raw)
        self.assertNotIn("/tmp/", cleaned)
        self.assertNotIn("C:\\", cleaned)
        self.assertNotIn("secret.docm", cleaned)
        self.assertNotIn("https://", cleaned)
        self.assertNotIn("4624877fd8a2af4b", cleaned)
        self.assertNotIn("0123456789abcdef01234567", cleaned)
        self.assertIn("VB2911", cleaned)

        trap = "blood trap: bounds_check in engine:engine.Compiler.compile_proc at pkg/engine/compiler.blood:2641: index 12 out of bounds for len 12"
        self.assertIn("index out of bounds", collect.sanitize_blocker(trap))

    def test_classify_blocker_buckets(self) -> None:
        self.assertEqual(
            collect.classify_blocker("VBA project is protected with a password or locked for viewing"),
            "protected_or_empty_or_damaged",
        )
        self.assertEqual(
            collect.classify_blocker("file has no standard module"),
            "protected_or_empty_or_damaged",
        )
        self.assertEqual(
            collect.classify_blocker("damaged VBA project (OvbaError.Cfb)"),
            "protected_or_empty_or_damaged",
        )
        for msg in (
            "[parse/VB2911] statement 'Open' is not supported yet",
            "[bind/VB2920] library name 'Dir' is not supported yet",
            "[bind/VB2920] library name 'Shell' is not supported yet",
            "[parse/VB2911] statement 'Name' is not supported yet",
            "[bind/VB2920] library name 'Kill' is not supported yet",
        ):
            self.assertEqual(collect.classify_blocker(msg), "sandbox_os_io", msg)
        for msg in (
            "[bind/VB2920] library name 'MonthName' is not supported yet",
            "blood trap: bounds_check",
            "[parse/VB2901] types of other libraries are not supported yet",
        ):
            self.assertEqual(collect.classify_blocker(msg), "fixable_vba_or_host", msg)

    def test_validation_measurement_stores_counts_only(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            split_dir = Path(tmp) / "validation"
            split_dir.mkdir()
            (split_dir / "deadbeef0123456789abcdef.docm").write_bytes(b"x")
            (split_dir / "aaaabbbbccccddddeeeeffff.docm").write_bytes(b"y")

            def fake_run(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
                if args == ["inspect"]:
                    return 0, ""
                if path.name.startswith("dead"):
                    return 0, ""
                return 1, "[parse/VB2911] statement 'Open' is not supported yet"

            with mock.patch.object(collect, "_run_vb", side_effect=fake_run):
                result = collect.measure_office_split(Path("vb"), split_dir, "word", 2, 10, record_blockers=False)

            self.assertNotIn("top_blockers", result)
            self.assertNotIn("buckets", result)
            self.assertEqual(result["total"], 2)
            self.assertEqual(result["pass_count"], 1)
            encoded = json.dumps(result)
            self.assertNotIn("deadbeef", encoded)
            self.assertNotIn("Open", encoded)
            self.assertNotIn(".docm", encoded)

    def test_history_deduplicates_and_orders_oldest_to_newest(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            store = Path(tmp) / "history.json"
            collect.update_history(store, {"commit": "b222222", "date": "2026-12-26", "docm_pass": 360})
            collect.update_history(store, {"commit": "a111111", "date": "2026-12-24", "docm_pass": 340})
            ordered = collect.update_history(store, {"commit": "b222222", "date": "2026-12-26", "docm_pass": 388})
            self.assertEqual([h["commit"] for h in ordered], ["a111111", "b222222"])
            self.assertEqual(ordered[1]["docm_pass"], 388)

    def test_render_html_is_self_contained_clean_and_chronological(self) -> None:
        payload = _sample_payload()
        self.assertEqual(payload["schema"], 1)
        html = render.render_html(payload)

        self.assertNotIn("http://", html)
        self.assertNotIn("https://", html)
        self.assertNotIn("<script", html.lower())
        self.assertIn("<svg", html)
        self.assertIn("2026-12-24", html)
        self.assertIn("Latest (2026-12-26)", html)
        self.assertLess(html.index("2026-12-24"), html.index("Latest (2026-12-26)"))

        # Descending buckets: 116 appears before 89 which appears before 79.
        self.assertLess(
            html.index("Remaining VBA and host gaps"),
            html.index("Protected, empty, or damaged"),
        )
        self.assertLess(
            html.index("Protected, empty, or damaged"),
            html.index("Sandbox operating system boundary"),
        )
        # Never leaks commit hashes, doc IDs, or filenames into reader HTML.
        self.assertNotIn("abc1234", html)
        self.assertNotIn("1111111", html)
        self.assertNotIn(".docm", html)
        self.assertNotIn(".xlsm", html)

    def test_render_html_single_history_point(self) -> None:
        payload = _sample_payload(history=[_sample_payload()["history"][0]])
        html = render.render_html(payload)
        self.assertIn("Only one measurement is recorded so far.", html)
        self.assertNotIn("<svg", html)
        self.assertNotIn("http://", html)
        self.assertNotIn("https://", html)

    def test_repo_conformance_and_benchmarks_parse(self) -> None:
        conf = collect.read_conformance(REPO_ROOT)
        self.assertGreaterEqual(conf["excel_vba71"]["total"], 187)
        self.assertEqual(conf["vbscript"]["total"], 29)
        self.assertEqual(conf["probes"]["total"], 12)
        self.assertEqual(conf["known_differences"], 0)

        benches = collect.read_benchmarks(REPO_ROOT)
        self.assertEqual(len(benches), 8)
        self.assertTrue(any("Cold start" in row["name"] for row in benches))

    def test_holdout_is_off_by_default(self) -> None:
        src = (COVERAGE_DIR / "collect.py").read_text(encoding="utf-8")
        self.assertIn('"--include-holdout", action="store_true"', src)


if __name__ == "__main__":
    unittest.main()
