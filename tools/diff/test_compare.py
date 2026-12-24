#!/usr/bin/env python3
"""Unit tests for tools/diff/compare.py."""

from __future__ import annotations

import copy
import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
DIFF_DIR = Path(__file__).resolve().parent
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import compare  # noqa: E402


PROBES_BAS = REPO_ROOT / "tests" / "probes" / "VbaProbes.bas"
PREDICTED_TXT = REPO_ROOT / "tests" / "probes" / "predicted.txt"


def _load_predicted_rows() -> list[str]:
    return PREDICTED_TXT.read_text(encoding="utf-8").splitlines()


def _make_observation(rows: list[str] | None = None, *, profile: str = "vba71-win64-excel-en-SG", sha: str | None = None) -> dict:
    actual_sha = sha if sha is not None else compare.canonical_sha256_file(PROBES_BAS)
    return {
        "schema": 1,
        "kind": "observation",
        "case": "vba-probes-composite",
        "entry": "VbaProbes.ProbeReport",
        "profile": profile,
        "outcome": "returned",
        "source": {
            "revision": "c788ef8",
            "canonical_sha256": actual_sha,
            "imported_sha256": "fd1c0e1bd2fd3c4401828d97bc0b60ef4c52450cf6ca8e13f7daff36113d9dd7",
            "line_ending_conversion": "lf_to_crlf",
        },
        "reference": {
            "host_product": "Microsoft Excel",
            "office_file_version": "16.0.20729.00000",
            "excel_version": "16.0",
            "excel_build": "20729",
            "process_arch": "x64",
            "vba_engine_version": "7.1.1144",
            "os_version": "10.0.26100.0",
            "locale": "en-SG",
            "ui_language_lcid": 1033,
            "calendar": "System.Globalization.GregorianCalendar",
            "time_zone": "Singapore Standard Time",
        },
        "capture": {
            "method": "excel_application_run",
            "runner_blob_sha1": "0123456789abcdef0123456789abcdef01234567",
            "repeats_verified": 2,
            "repeat_ids": ["run-1", "run-2"],
            "captured_at_utc": ["2026-12-24T05:00:00Z", "2026-12-24T05:00:05Z"],
            "reviewed_origin": "tests/probes/VbaProbes.bas",
        },
        "result": {
            "type": "String",
            "ends_with_crlf": True,
            "rows": list(_load_predicted_rows() if rows is None else rows),
        },
    }


def _make_prediction(rows: list[str] | None = None, *, profile: str = "vba71-win64-excel-en-US") -> dict:
    return {
        "schema": 1,
        "kind": "prediction",
        "case": "vba-probes-composite",
        "profile": profile,
        "outcome": "returned",
        "result": {
            "type": "String",
            "rows": list(_load_predicted_rows() if rows is None else rows),
        },
    }


class TestCompare(unittest.TestCase):
    def test_exact_match_raw_and_json(self) -> None:
        obs = _make_observation()
        rows = _load_predicted_rows()

        raw_report = compare.compare_records(obs, candidate_rows=rows, source_path=PROBES_BAS)
        self.assertEqual(raw_report["status"], "matched")
        self.assertTrue(raw_report["match"])
        self.assertEqual(raw_report["counts"]["matched"], 12)
        self.assertEqual(raw_report["counts"]["mismatched"], 0)
        self.assertIsNone(raw_report["first_diff_index"])
        self.assertTrue(raw_report["source_digest"]["matched"])

        cand_json = {
            "schema": 1,
            "kind": "candidate",
            "case": "vba-probes-composite",
            "profile": "vba71-win64-excel-en-SG",
            "outcome": "returned",
            "source": {"canonical_sha256": compare.canonical_sha256_file(PROBES_BAS)},
            "result": {"type": "String", "rows": rows},
        }
        json_report = compare.compare_records(obs, candidate_json=cand_json, source_path=PROBES_BAS)
        self.assertEqual(json_report["status"], "matched")
        self.assertTrue(json_report["match"])

    def test_single_vartype_change(self) -> None:
        obs = _make_observation()
        cand = _load_predicted_rows()
        # true_as_integer|2|-1 -> true_as_integer|3|-1 (Integer -> Long)
        cand[2] = "true_as_integer|3|-1"

        report = compare.compare_records(obs, candidate_rows=cand, source_path=PROBES_BAS)
        self.assertEqual(report["status"], "mismatched")
        self.assertFalse(report["match"])
        self.assertEqual(report["first_diff_index"], 2)
        self.assertEqual(len(report["diffs"]), 1)
        self.assertEqual(report["diffs"][0]["kind"], "vartype_mismatch")
        self.assertEqual(report["diffs"][0]["expected_vartype"], "2")
        self.assertEqual(report["diffs"][0]["actual_vartype"], "3")

    def test_row_order_swap(self) -> None:
        obs = _make_observation()
        cand = _load_predicted_rows()
        cand[3], cand[4] = cand[4], cand[3]

        report = compare.compare_records(obs, candidate_rows=cand, source_path=PROBES_BAS)
        self.assertEqual(report["status"], "mismatched")
        self.assertFalse(report["match"])
        self.assertEqual(report["first_diff_index"], 3)
        self.assertEqual(len(report["diffs"]), 2)
        self.assertEqual(report["diffs"][0]["kind"], "order_mismatch")
        self.assertEqual(report["diffs"][1]["kind"], "order_mismatch")

    def test_value_mismatch_preserves_all_diffs(self) -> None:
        obs = _make_observation()
        cand = _load_predicted_rows()
        cand[3] = "round_2_5|2|3"
        cand[10] = "integer_product_error|3|0"

        report = compare.compare_records(obs, candidate_rows=cand, source_path=PROBES_BAS)
        self.assertEqual(report["status"], "mismatched")
        self.assertEqual(report["first_diff_index"], 3)
        self.assertEqual(len(report["diffs"]), 2)
        self.assertEqual(report["diffs"][0]["kind"], "value_mismatch")
        self.assertEqual(report["diffs"][1]["kind"], "value_mismatch")
        self.assertEqual(report["diffs"][1]["index"], 10)

    def test_profile_mismatch(self) -> None:
        obs = _make_observation(profile="vba71-win64-excel-en-SG")
        cand_json = {
            "schema": 1,
            "profile": "vba71-win64-excel-en-US",
            "outcome": "returned",
            "result": {"type": "String", "rows": _load_predicted_rows()},
        }
        report = compare.compare_records(obs, candidate_json=cand_json, source_path=PROBES_BAS)
        self.assertEqual(report["status"], "profile_mismatch")
        self.assertFalse(report["match"])

        cli_flag_report = compare.compare_records(
            obs,
            candidate_rows=_load_predicted_rows(),
            expected_profile="vba71-win64-excel-en-US",
        )
        self.assertEqual(cli_flag_report["status"], "profile_mismatch")

    def test_stale_source_digest_rejection(self) -> None:
        obs = _make_observation(sha="0" * 64)
        report = compare.compare_records(obs, candidate_rows=_load_predicted_rows(), source_path=PROBES_BAS)
        self.assertEqual(report["status"], "stale_input")
        self.assertFalse(report["match"])
        self.assertFalse(report["source_digest"]["matched"])

        # Candidate carrying a stale digest must also be rejected.
        obs_ok = _make_observation()
        cand_json = {
            "schema": 1,
            "profile": "vba71-win64-excel-en-SG",
            "outcome": "returned",
            "source": {"canonical_sha256": "f" * 64},
            "result": {"type": "String", "rows": _load_predicted_rows()},
        }
        report2 = compare.compare_records(obs_ok, candidate_json=cand_json, source_path=PROBES_BAS)
        self.assertEqual(report2["status"], "stale_input")

    def test_duplicate_row_rejection(self) -> None:
        obs = _make_observation()
        cand = _load_predicted_rows()
        cand[5] = cand[4]  # duplicate round_3_5

        report = compare.compare_records(obs, candidate_rows=cand, source_path=PROBES_BAS)
        self.assertEqual(report["status"], "duplicate_row")
        self.assertFalse(report["match"])
        self.assertEqual(report["first_diff_index"], 5)

    def test_truncated_row_and_truncated_list_rejection(self) -> None:
        obs = _make_observation()

        # Truncated single line (missing value field).
        bad_line = _load_predicted_rows()
        bad_line[5] = "concat|8"
        report1 = compare.compare_records(obs, candidate_rows=bad_line, source_path=PROBES_BAS)
        self.assertEqual(report1["status"], "truncated_row")
        self.assertFalse(report1["match"])
        self.assertEqual(report1["first_diff_index"], 5)

        # Truncated list (fewer rows than reference).
        short_list = _load_predicted_rows()[:-2]
        report2 = compare.compare_records(obs, candidate_rows=short_list, source_path=PROBES_BAS)
        self.assertEqual(report2["status"], "truncated_row")
        self.assertFalse(report2["match"])
        self.assertEqual(report2["first_diff_index"], 10)
        self.assertEqual(report2["counts"]["missing"], 2)

    def test_unknown_schema_and_incomplete_observation_rejection(self) -> None:
        bad_schema = _make_observation()
        bad_schema["schema"] = 99
        report1 = compare.compare_records(bad_schema, candidate_rows=_load_predicted_rows())
        self.assertEqual(report1["status"], "invalid_record")
        self.assertIn("schema", report1["errors"][0].lower())

        bool_schema = _make_observation()
        bool_schema["schema"] = True
        report_bool = compare.compare_records(bool_schema, candidate_rows=_load_predicted_rows())
        self.assertEqual(report_bool["status"], "invalid_record")

        incomplete = copy.deepcopy(_make_observation())
        del incomplete["capture"]
        report2 = compare.compare_records(incomplete, candidate_rows=_load_predicted_rows())
        self.assertEqual(report2["status"], "invalid_record")
        self.assertTrue(any("capture" in err for err in report2["errors"]))

    def test_canonical_sha256_lf_crlf_equivalence(self) -> None:
        lf_bytes = b"Option Explicit\nPublic Sub Main()\nEnd Sub\n"
        crlf_bytes = b"Option Explicit\r\nPublic Sub Main()\r\nEnd Sub\r\n"
        self.assertEqual(
            compare.canonical_sha256_bytes(lf_bytes),
            compare.canonical_sha256_bytes(crlf_bytes),
        )

    def test_cli_json_and_scorecard(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ref_path = Path(tmp) / "ref.json"
            ref_path.write_text(json.dumps(_make_prediction()), encoding="utf-8")

            buf_json = io.StringIO()
            with redirect_stdout(buf_json):
                rc = compare.main([
                    "--reference", str(ref_path),
                    "--candidate", str(PREDICTED_TXT),
                    "--format", "json",
                ])
            self.assertEqual(rc, 0)
            parsed = json.loads(buf_json.getvalue())
            self.assertEqual(parsed["status"], "matched")
            self.assertEqual(parsed["counts"]["matched"], 12)

            buf_card = io.StringIO()
            with redirect_stdout(buf_card):
                rc2 = compare.main([
                    "--reference", str(ref_path),
                    "--candidate", str(PREDICTED_TXT),
                    "--format", "scorecard",
                ])
            self.assertEqual(rc2, 0)
            card = buf_card.getvalue()
            self.assertIn("Visual Blood vs Microsoft Reference — VBA Quirks Parity Scorecard", card)
            self.assertIn("12/12", card)
            self.assertIn("Banker's rounding", card)


if __name__ == "__main__":
    unittest.main()
