#!/usr/bin/env python3
"""Unit tests for Visual Blood's private coverage collector and HTML renderer."""

from __future__ import annotations

import json
from pathlib import Path
import re
import shutil
import subprocess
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


def _sample_payload(history: list[dict] | None = None, conformance: dict | None = None) -> dict:
    return {
        "schema": 1,
        "meta": {
            "commit": "abc1234",
            "source_commit": "abc1234",
            "date": "2026-12-26",
            "measured_at": "2026-12-26T08:00:00Z",
            "subject": "Sample run",
            "binary_sha256": "a" * 64,
            "blood_version": "blood 0.0.23",
            "host_profile": "linux-x86_64",
        },
        "datasets": {
            "f-office-docm": {
                "visible": {
                    "total": 672,
                    "inspect_ok": 600,
                    "protected": 70,
                    "damaged": 1,
                    "timed_out": 1,
                    "unlocked": 602,
                    "pass_count": 388,
                    "check_standalone_pass": 217,
                    "check_host_pass": 388,
                    "unlocked_non_empty": 584,
                    "buckets": {
                        "fixable_vba_or_host": 115,
                        "protected_or_empty_or_damaged": 89,
                        "sandbox_os_io": 79,
                        "timed_out": 1,
                    },
                    "top_blockers": [
                        {"message": "VBA project is protected with a password or locked for viewing", "count": 70, "bucket": "protected_or_empty_or_damaged"},
                        {"message": "[parse/VB2911] statement 'Open' is not supported yet", "count": 27, "bucket": "sandbox_os_io"},
                        {"message": "[bind/VB2920] library name 'Dir$' is not supported yet", "count": 23, "bucket": "sandbox_os_io"},
                        {"message": "file has no standard module", "count": 18, "bucket": "protected_or_empty_or_damaged"},
                        {"message": "[bind/VB2920] library name 'MonthName' is not supported yet", "count": 9, "bucket": "fixable_vba_or_host"},
                    ],
                },
                "validation": {
                    "total": 100,
                    "inspect_ok": 90,
                    "protected": 10,
                    "damaged": 0,
                    "timed_out": 0,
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
                    "timed_out": 0,
                    "unlocked": 241,
                    "pass_count": 128,
                    "check_standalone_pass": 23,
                    "check_host_pass": 128,
                    "unlocked_non_empty": 241,
                    "buckets": {
                        "protected_or_empty_or_damaged": 44,
                        "timed_out": 0,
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
                    "timed_out": 0,
                    "top_blockers": [],
                },
            },
        },
        "conformance": conformance if conformance is not None else {
            "excel_vba71": {"status": "unmeasured", "pass_count": None, "total": 193, "known_differences": None},
            "vbscript": {"status": "unmeasured", "pass_count": None, "total": 29, "known_differences": None},
            "probes": {"status": "unmeasured", "pass_count": None, "total": 12, "known_differences": None},
            "word_scenarios": {"status": "unmeasured", "pass_count": None, "total": None, "known_differences": None},
            "known_differences": None,
        },
        "benchmarks": [
            {"name": "Fibonacci(20), 300 times", "excel_ms": "251.9 ms", "vm_speedup": "1.58x", "native_speedup": "5.71x"},
            {"name": "Cold start (hello.bas)", "excel_ms": "616.7 ms", "vm_speedup": "31.63x", "native_speedup": "31.76x"},
        ],
        "history": history if history is not None else [
            {
                "commit": "1111111",
                "binary_sha256": "1" * 64,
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
                "binary_sha256": "2" * 64,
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
        self.assertEqual(collect.classify_blocker("timeout after 30s"), "timed_out")
        for msg in (
            "[parse/VB2911] statement 'Open' is not supported yet",
            "[parse/VB2911] statement 'Print' is not supported yet",
            "[parse/VB2911] statement 'Line' is not supported yet",
            "[parse/VB2901] file numbers are not supported yet (Close #1)",
            "[bind/VB2920] library name 'Dir' is not supported yet",
            "[bind/VB2920] library name 'Dir$' is not supported yet",
            "[bind/VB2920] library name 'Environ$' is not supported yet",
            "[bind/VB2920] library name 'FreeFile' is not supported yet",
            "[bind/VB2920] library name 'GetSetting' is not supported yet",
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

    def test_timeouts_are_disjoint_from_damaged_files(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            split_dir = Path(tmp) / "visible"
            split_dir.mkdir()
            for name in ("ok.docm", "prot.docm", "dmg.docm", "slow.docm"):
                (split_dir / name).write_bytes(b"x")

            def fake_run(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
                if path.name == "ok.docm":
                    return 0, ""
                if path.name == "prot.docm":
                    return 3, "VBA project is protected with a password or locked for viewing"
                if path.name == "dmg.docm":
                    return 3, "damaged VBA project (OvbaError.Cfb)"
                return 124, "timeout after 30s"

            with mock.patch.object(collect, "_run_vb", side_effect=fake_run):
                result = collect.measure_office_split(Path("vb"), split_dir, "word", 2, 30, record_blockers=True)

            self.assertEqual(result["total"], 4)
            self.assertEqual(result["inspect_ok"], 1)
            self.assertEqual(result["protected"], 1)
            self.assertEqual(result["damaged"], 1)
            self.assertEqual(result["timed_out"], 1)
            self.assertEqual(
                result["inspect_ok"] + result["protected"] + result["damaged"] + result["timed_out"],
                result["total"],
            )
            self.assertEqual(result["check_host_timeouts"], 1)
            # Timeouts remain in check_readable as failures (not subtracted from denominator).
            self.assertEqual(result["check_readable"], 3)
            self.assertEqual(result["buckets"]["timed_out"], 1)
            self.assertEqual(result["buckets"]["protected_or_empty_or_damaged"], 2)

    def test_load_exclusions_validates_keys_and_notes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            bad = Path(tmp) / "bad.json"
            bad.write_text(json.dumps({
                "split": "visible",
                "datasets": {"f-office-docm": {"a.docm": {"reason": "broken_syntax", "note": "   "}}},
            }), encoding="utf-8")
            with self.assertRaises(ValueError):
                collect.load_exclusions(bad)
            bad.write_text(json.dumps({
                "split": "visible",
                "datasets": {"f-office-docm": {"a.docm": {"reason": "broken_syntax", "note": "ok", "extra": 1}}},
            }), encoding="utf-8")
            with self.assertRaises(ValueError):
                collect.load_exclusions(bad)

    def test_damaged_file_passing_host_check_is_not_double_subtracted(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            split_dir = Path(tmp) / "visible"
            split_dir.mkdir()
            for name in ("ok.docm", "weird_pass.docm", "dmg_fail.docm", "slow.docm"):
                (split_dir / name).write_bytes(b"x")

            def fake_run(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
                if args == ["inspect"]:
                    if path.name in ("weird_pass.docm", "dmg_fail.docm"):
                        return 3, "damaged VBA project (OvbaError.Cfb)"
                    return 0, ""
                if path.name == "dmg_fail.docm":
                    return 3, "damaged VBA project (OvbaError.Cfb)"
                if path.name == "slow.docm":
                    return 124, "timeout after 30s"
                return 0, ""

            with mock.patch.object(collect, "_run_vb", side_effect=fake_run):
                result = collect.measure_office_split(Path("vb"), split_dir, "word", 2, 30, record_blockers=True)

            self.assertEqual(result["check_host_pass"], 2)
            self.assertEqual(result["damaged_host_fail"], 1)
            self.assertEqual(result["check_host_timeouts"], 1)
            # Only dmg_fail leaves the denominator; weird_pass and slow both stay in!
            self.assertEqual(result["check_readable"], 3)
            self.assertEqual(result["raw_check_readable"], 3)

    def test_check_readable_includes_view_locked_files_and_never_undercounts(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            split_dir = Path(tmp) / "visible"
            split_dir.mkdir()
            # 3 view-locked files that compile cleanly, 1 normal pass, 1 empty, 1 damaged.
            names = ("vl1.docm", "vl2.docm", "vl3.docm", "ok.docm", "empty.docm", "dmg.docm")
            for name in names:
                (split_dir / name).write_bytes(b"x")

            def fake_run(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
                if args == ["inspect"]:
                    if path.name.startswith("vl"):
                        return 3, "VBA project is protected with a password or locked for viewing"
                    if path.name == "dmg.docm":
                        return 3, "damaged VBA project (OvbaError.Cfb)"
                    return 0, ""
                if path.name == "empty.docm":
                    return 1, "file has no standard module"
                if path.name == "dmg.docm":
                    return 3, "damaged VBA project (OvbaError.Cfb)"
                return 0, ""

            with mock.patch.object(collect, "_run_vb", side_effect=fake_run):
                result = collect.measure_office_split(Path("vb"), split_dir, "word", 2, 30, record_blockers=True)

            self.assertEqual(result["total"], 6)
            self.assertEqual(result["view_locked"], 3)
            self.assertEqual(result["protected"], 3)
            self.assertEqual(result["no_std_module"], 1)
            self.assertEqual(result["damaged"], 1)
            self.assertEqual(result["check_host_pass"], 4)
            # Honest denominator: 6 - 1 (empty) - 1 (damaged) - 0 (timed_out) = 4 (includes all 3 view-locked!).
            self.assertEqual(result["check_readable"], 4)
            self.assertGreaterEqual(result["check_readable"], result["check_host_pass"])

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

    def test_history_keyed_by_commit_and_binary_sha256(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            store = Path(tmp) / "history.json"
            collect.update_history(
                store,
                {"commit": "b222222", "binary_sha256": "aaa", "date": "2026-12-26", "measured_at": "2026-12-26T01:00:00Z", "docm_pass": 360},
            )
            collect.update_history(
                store,
                {"commit": "a111111", "binary_sha256": "000", "date": "2026-12-24", "measured_at": "2026-12-24T01:00:00Z", "docm_pass": 340},
            )
            # Same commit, DIFFERENT binary hash -> MUST be preserved as a separate entry!
            collect.update_history(
                store,
                {"commit": "b222222", "binary_sha256": "bbb", "date": "2026-12-26", "measured_at": "2026-12-26T02:00:00Z", "docm_pass": 388},
            )
            # Same commit AND same binary hash -> MUST replace in place!
            ordered = collect.update_history(
                store,
                {"commit": "b222222", "binary_sha256": "aaa", "date": "2026-12-26", "measured_at": "2026-12-26T01:30:00Z", "docm_pass": 365},
            )
            self.assertEqual(len(ordered), 3)
            self.assertEqual(
                [(h["commit"], h["binary_sha256"], h["docm_pass"]) for h in ordered],
                [
                    ("a111111", "000", 340),
                    ("b222222", "aaa", 365),
                    ("b222222", "bbb", 388),
                ],
            )

    def test_conformance_without_live_results_is_unmeasured_and_stale_when_mismatched(self) -> None:
        unmeasured = collect.read_conformance(REPO_ROOT)
        for key in ("excel_vba71", "vbscript", "probes", "word_scenarios"):
            self.assertEqual(unmeasured[key]["status"], "unmeasured", key)
            self.assertIsNone(unmeasured[key]["pass_count"], key)
        self.assertGreaterEqual(unmeasured["excel_vba71"]["total"], 187)
        self.assertGreaterEqual(unmeasured["vbscript"]["total"], 30)
        self.assertEqual(unmeasured["probes"]["total"], 12)
        self.assertIsNone(unmeasured["word_scenarios"]["total"])

        stale = collect.read_conformance(
            REPO_ROOT,
            measured_results={
                "excel_vba71": {
                    "status": "measured",
                    "pass_count": 190,
                    "total": 193,
                    "known_differences": 3,
                    "source_commit": "oldhash",
                    "binary_sha256": "oldsha",
                }
            },
            expected_commit="newhash",
            expected_sha256="newsha",
        )
        self.assertEqual(stale["excel_vba71"]["status"], "stale")
        self.assertEqual(stale["excel_vba71"]["pass_count"], 190)

        fresh = collect.read_conformance(
            REPO_ROOT,
            measured_results={
                "word_scenarios": {
                    "status": "measured",
                    "pass_count": 34,
                    "total": 35,
                    "known_differences": 1,
                    "source_commit": "same",
                    "binary_sha256": "samesha",
                }
            },
            expected_commit="same",
            expected_sha256="samesha",
        )
        self.assertEqual(fresh["word_scenarios"]["status"], "measured")
        self.assertEqual(fresh["word_scenarios"]["pass_count"], 34)

    def test_render_html_has_no_hardcoded_word_scenarios_and_is_self_contained(self) -> None:
        payload = _sample_payload()
        self.assertEqual(payload["schema"], 1)
        html = render.render_html(payload)

        self.assertNotIn("http://", html)
        self.assertNotIn("https://", html)
        self.assertNotIn("34 / 35", html)
        self.assertNotIn("pass_count: 34", html)
        self.assertIn("Not run", html)
        self.assertIn("color-scheme: dark;", html)
        self.assertIn("--background: #0d0d0d;", html)
        self.assertIn("--card: #1a1a19;", html)
        self.assertIn("--series-1: #3987e5;", html)
        self.assertIn('id="initial-coverage"', html)
        self.assertIn("Over the commits of main", html)
        self.assertIn("First symptoms", html)
        self.assertIn("Holdout set", html)
        self.assertIn("Speed", html)
        self.assertNotIn("/home/", html)
        self.assertNotIn("deadbeef", html)

    def test_render_html_single_history_point(self) -> None:
        payload = _sample_payload(history=[_sample_payload()["history"][0]])
        html = render.render_html(payload)
        self.assertIn('id="initial-coverage"', html)
        self.assertNotIn("http://", html)
        self.assertNotIn("https://", html)

    def test_git_meta_records_binary_sha_blood_version_and_host_profile(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            fake_vb = Path(tmp) / "vb"
            fake_vb.write_bytes(b"binary-bytes")
            meta = collect.git_meta(REPO_ROOT, fake_vb)
            self.assertTrue(meta["source_commit"])
            self.assertEqual(len(meta["binary_sha256"]), 64)
            self.assertTrue(meta["blood_version"])
            self.assertIn("-", meta["host_profile"])

    def test_repo_benchmarks_parse(self) -> None:
        benches = collect.read_benchmarks(REPO_ROOT)
        self.assertEqual(len(benches), 8)
        self.assertTrue(any("Cold start" in row["name"] for row in benches))

    def test_holdout_is_off_by_default(self) -> None:
        src = (COVERAGE_DIR / "collect.py").read_text(encoding="utf-8")
        self.assertIn('"--include-holdout", action="store_true"', src)

    def test_load_exclusions_validates_split_and_reasons(self) -> None:
        real_path = COVERAGE_DIR / "excluded_visible.json"
        loaded = collect.load_exclusions(real_path)
        self.assertIn("f-office-docm", loaded)
        self.assertIn("f-office-xlsm", loaded)
        for ds_map in loaded.values():
            for meta in ds_map.values():
                self.assertIn(meta["reason"], collect.EXCLUSION_REASONS)
                self.assertNotIn("/home/", meta["note"])
                self.assertNotIn("/tmp/", meta["note"])

        self.assertEqual(collect.load_exclusions(None), {})

        with tempfile.TemporaryDirectory() as tmp:
            bad_split = Path(tmp) / "bad_split.json"
            bad_split.write_text(json.dumps({"split": "validation", "datasets": {}}), encoding="utf-8")
            with self.assertRaises(ValueError):
                collect.load_exclusions(bad_split)

            bad_reason = Path(tmp) / "bad_reason.json"
            bad_reason.write_text(
                json.dumps({"split": "visible", "datasets": {"f-office-docm": {"a.docm": {"reason": "real_vb_bug"}}}}),
                encoding="utf-8",
            )
            with self.assertRaises(ValueError):
                collect.load_exclusions(bad_reason)

    def test_exclusions_apply_only_to_visible_and_update_blockers_and_history(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            split_dir = Path(tmp) / "visible"
            split_dir.mkdir()
            for name in ("ok.docm", "broken.docm", "ext.docm", "now_ok.docm", "real_bug.docm", "empty.docm"):
                (split_dir / name).write_bytes(b"x")

            exclusions = {
                "broken.docm": {"reason": "broken_syntax", "note": "missing End If"},
                "ext.docm": {"reason": "missing_external_ref", "note": "missing add-in"},
                "now_ok.docm": {"reason": "broken_syntax", "note": "stale entry that passes"},
            }

            def fake_run(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
                if args == ["inspect"]:
                    return 0, ""
                if path.name in ("ok.docm", "now_ok.docm"):
                    return 0, ""
                if path.name == "empty.docm":
                    return 3, "file has no standard module"
                if path.name == "broken.docm":
                    return 3, "[parse/VB2003] 'If' block has no 'End If'"
                if path.name == "ext.docm":
                    return 3, "[bind/VB2102] procedure 'ExternalHelper' is not defined"
                return 3, "[bind/VB2109] only an array can be assigned to an array"

            with mock.patch.object(collect, "_run_vb", side_effect=fake_run):
                vis = collect.measure_office_split(
                    Path("vb"), split_dir, "word", 2, 30, record_blockers=True, exclusions=exclusions
                )
                val = collect.measure_office_split(
                    Path("vb"), split_dir, "word", 2, 30, record_blockers=False, exclusions=exclusions
                )

            # Visible: 6 total - 1 empty - 2 failing excluded (now_ok.docm passes so stays in denom!) = 3.
            self.assertEqual(vis["excluded_broken"], 2)
            self.assertEqual(vis["excluded_by_reason"]["broken_syntax"], 1)
            self.assertEqual(vis["excluded_by_reason"]["missing_external_ref"], 1)
            self.assertEqual(vis["excluded_by_reason"]["win32_declare_only"], 0)
            self.assertEqual(vis["check_host_pass"], 2)
            self.assertEqual(vis["check_readable"], 3)
            blocker_msgs = [b["message"] for b in vis["top_blockers"]]
            self.assertNotIn("[parse/VB2003] 'If' block has no 'End If'", blocker_msgs)
            self.assertNotIn("[bind/VB2102] procedure 'ExternalHelper' is not defined", blocker_msgs)
            self.assertIn("[bind/VB2109] only an array can be assigned to an array", blocker_msgs)

            # Validation: exclusions NEVER applied!
            self.assertNotIn("excluded_broken", val)
            self.assertNotIn("excluded_by_reason", val)
            self.assertEqual(val["check_readable"], 5)

            entry = collect.build_history_entry(
                {"commit": "abc", "date": "2026-12-26", "subject": "x"},
                {"f-office-docm": {"visible": vis}},
                {},
            )
            self.assertEqual(entry["docm_excluded_broken"], 2)
            self.assertEqual(entry["docm_excluded_by_reason"]["broken_syntax"], 1)

    def test_render_html_shows_transparent_exclusion_footer_and_valid_js(self) -> None:
        payload = _sample_payload()
        docm_vis = payload["datasets"]["f-office-docm"]["visible"]
        docm_vis["excluded_broken"] = 54
        docm_vis["excluded_by_reason"] = {
            "broken_syntax": 33,
            "missing_external_ref": 17,
            "win32_declare_only": 4,
            "compiled_stub": 0,
            "unsupported_cp0": 0,
        }
        xlsm_vis = payload["datasets"]["f-office-xlsm"]["visible"]
        xlsm_vis["excluded_broken"] = 5
        xlsm_vis["excluded_by_reason"] = {
            "broken_syntax": 0,
            "missing_external_ref": 0,
            "win32_declare_only": 0,
            "compiled_stub": 4,
            "unsupported_cp0": 1,
        }
        html = render.render_html(payload)
        for label in ("broken source", "external ref", "win32-only", "compiled stub", "ambiguous cp0"):
            self.assertIn(label, html)

        if shutil.which("node"):
            scripts = re.findall(r"<script>(.*?)</script>", html, re.DOTALL)
            self.assertEqual(len(scripts), 1)
            with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as tf:
                tf.write(scripts[0])
                js_path = Path(tf.name)
            try:
                proc = subprocess.run(["node", "--check", str(js_path)], capture_output=True, text=True, check=False)
                self.assertEqual(proc.returncode, 0, proc.stderr)
            finally:
                js_path.unlink(missing_ok=True)

    def test_crashes_stay_in_denominator_and_standalone_never_exceeds_readable(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            split_dir = Path(tmp) / "visible"
            split_dir.mkdir()
            names = ("ok.docm", "crash_inspect.docm", "crash_check.docm", "excl_standalone.docm")
            for name in names:
                (split_dir / name).write_bytes(b"x")

            exclusions = {
                "crash_check.docm": {"reason": "broken_syntax", "note": "must not mask crash"},
                "excl_standalone.docm": {"reason": "broken_syntax", "note": "passes standalone, fails host"},
            }

            def fake_run(vb: Path, args: list[str], path: Path, timeout: int) -> tuple[int, str]:
                if args == ["inspect"]:
                    if path.name == "crash_inspect.docm":
                        return 134, "blood trap: bounds_check"
                    return 0, ""
                if args == ["check", "--host", "word"]:
                    if path.name == "ok.docm":
                        return 0, ""
                    if path.name == "crash_inspect.docm":
                        return -11, "signal 11"
                    if path.name == "crash_check.docm":
                        return 70, "blood trap: panic"
                    return 1, "[parse/VB2003] broken"
                # Standalone `vb check`: both ok.docm AND excl_standalone.docm pass!
                if path.name in ("ok.docm", "excl_standalone.docm"):
                    return 0, ""
                return 1, "[bind/VB2103] fail"

            with mock.patch.object(collect, "_run_vb", side_effect=fake_run):
                vis = collect.measure_office_split(
                    Path("vb"), split_dir, "word", 2, 30, record_blockers=True, exclusions=exclusions
                )

            # Neither crash leaves the denominator or becomes damaged or excluded!
            self.assertEqual(vis["damaged"], 0)
            self.assertEqual(vis["inspect_crashes"], 1)
            self.assertEqual(vis["check_host_crashes"], 2)
            self.assertEqual(vis["excluded_broken"], 1)  # only excl_standalone.docm
            # 4 total - 1 excluded = 3 readable (both crashes remain failures in denominator)
            self.assertEqual(vis["check_readable"], 3)
            self.assertEqual(vis["raw_check_readable"], 4)
            # Standalone readable numerator excludes excl_standalone.docm so it is 1/3, NEVER 2/1!
            self.assertEqual(vis["check_standalone_pass"], 2)
            self.assertEqual(vis["check_standalone_pass_readable"], 1)
            self.assertEqual(vis["check_standalone_pass_raw"], 2)
            self.assertLessEqual(vis["check_standalone_pass_readable"], vis["check_readable"])

    def test_load_exclusions_rejects_duplicate_keys_and_missing_split(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            dup = Path(tmp) / "dup.json"
            dup.write_text(
                '{"split": "visible", "datasets": {"f-office-docm": {"a.docm": {"reason": "broken_syntax", "note": "1"}, "a.docm": {"reason": "broken_syntax", "note": "2"}}}}',
                encoding="utf-8",
            )
            with self.assertRaises(ValueError):
                collect.load_exclusions(dup)

            no_split = Path(tmp) / "no_split.json"
            no_split.write_text('{"datasets": {}}', encoding="utf-8")
            with self.assertRaises(ValueError):
                collect.load_exclusions(no_split)


if __name__ == "__main__":
    unittest.main()
