#!/usr/bin/env python3
"""Unit tests for the conformance corpus and tools/diff/batch_pack.py."""

from __future__ import annotations

import json
from pathlib import Path
import struct
import sys
import tempfile
import unittest
import zipfile

REPO_ROOT = Path(__file__).resolve().parents[2]
DIFF_DIR = Path(__file__).resolve().parent
REF_DIR = REPO_ROOT / "tools" / "reference"
for path in (DIFF_DIR, REF_DIR):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

import batch_pack as bp  # noqa: E402
import compare  # noqa: E402
import pack_xlsm as px  # noqa: E402
import test_pack_xlsm as tpx  # noqa: E402

CONFORMANCE_DIR = REPO_ROOT / "tests" / "conformance"
EXPECTED_CASES = {
    "values.uninitialized-empty",
    "values.empty-string-subtype",
    "values.null-add",
    "values.empty-add",
    "values.true-as-integer",
    "values.false-and-not",
    "values.round-2-5",
    "values.round-neg-2-5",
    "values.round-3-5",
    "values.round-vs-fix-int",
    "strings.concat-amp",
    "strings.concat-vs-plus",
    "arrays.negative-lbound",
    "arrays.option-base-explicit-lbound",
    "arrays.inclusive-ubound",
    "arrays.ubound-oob-error",
    "calls.byref-direct",
    "calls.byref-aliased-twice",
    "calls.parenthesized-temp",
    "calls.byval-copy",
    "arithmetic.integer-product-overflow",
    "arithmetic.integer-product-unhandled",
    "arithmetic.long-product-widened",
    "arithmetic.widen-after-product-overflow",
}


class TestConformanceCorpusAndBatchPack(unittest.TestCase):
    def test_discovers_all_24_cases_and_validates_predictions(self) -> None:
        cases = bp.discover_cases(CONFORMANCE_DIR)
        self.assertEqual(len(cases), 24)

        ids = [c.case_id for c in cases]
        self.assertEqual(len(ids), len(set(ids)), "Duplicate case IDs found")
        self.assertEqual(set(ids), EXPECTED_CASES)
        self.assertEqual(ids, sorted(ids), "Cases must be returned in deterministic sorted order")

        mod_names = [c.entry_module_name for c in cases]
        self.assertEqual(len(mod_names), len(set(m.lower() for m in mod_names)))
        for name in mod_names:
            self.assertLessEqual(len(name), 31)
            self.assertRegex(name, r"^[A-Za-z][A-Za-z0-9_]*$")

        for entry in cases:
            self.assertEqual(entry.prediction["schema"], 1)
            self.assertEqual(entry.prediction["kind"], "prediction")
            self.assertEqual(entry.prediction["case"], entry.case_id)
            self.assertEqual(entry.prediction["outcome"], "returned")
            self.assertEqual(entry.prediction["result"]["type"], "String")
            self.assertEqual(compare.validate_reference_record(entry.prediction), [])

            row_line = f"{entry.case_id}|{entry.prediction['result']['value']}"
            parsed, errors = compare.parse_probe_rows([row_line])
            self.assertEqual(errors, [], f"Prediction row invalid for {entry.case_id}: {row_line!r}")
            self.assertEqual(len(parsed), 1)

            bas_text = entry.bas_paths[0].read_text(encoding="utf-8")
            self.assertIn('Attribute VB_Name = "', bas_text)
            self.assertIn("Option Explicit", bas_text)
            self.assertIn("Public Function Probe() As String", bas_text)

    def test_packs_all_24_modules_and_batch_runner_into_valid_xlsm(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsm = Path(tmp) / "conformance-batch.xlsm"
            cases = bp.pack_conformance_xlsm(CONFORMANCE_DIR, out_xlsm)
            self.assertEqual(len(cases), 24)
            self.assertTrue(out_xlsm.is_file())

            with zipfile.ZipFile(out_xlsm, "r") as zf:
                self.assertIn("xl/vbaProject.bin", zf.namelist())
                vba_bin = zf.read("xl/vbaProject.bin")

            parsed = tpx._parse_cfb_v3(vba_bin)
            project_text = parsed["PROJECT"].decode("cp1252")
            self.assertIn("Module=BatchRunner", project_text)

            vba = parsed["VBA"]
            assert isinstance(vba, dict)
            _r1, version, _r2, _r3 = struct.unpack("<HHBH", vba["_VBA_PROJECT"])
            self.assertEqual(version, 0xFFFF)

            runner_src = px.decompress_ovba(vba["BatchRunner"]).decode("cp1252")
            self.assertIn("Public Function RunAll() As String", runner_src)
            dir_raw = px.decompress_ovba(vba["dir"])

            for entry in cases:
                mod = entry.entry_module_name
                self.assertIn(f"Module={mod}", project_text)
                self.assertIn(mod.encode("cp1252"), dir_raw)
                self.assertIn(mod, vba)
                self.assertIn(f'"{entry.case_id}|" & {mod}.Probe() & vbCrLf', runner_src)

                mod_src = px.decompress_ovba(vba[mod]).decode("cp1252")
                self.assertIn(f'Attribute VB_Name = "{mod}"', mod_src)
                self.assertIn("Public Function Probe() As String", mod_src)

    def test_rejects_observation_kind_in_prediction_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            case_dir = Path(tmp) / "values" / "bad"
            case_dir.mkdir(parents=True)
            (case_dir / "Case.bas").write_text(
                'Attribute VB_Name = "Case"\nOption Explicit\nPublic Function Probe() As String\n    Probe = "2|1"\nEnd Function\n',
                encoding="utf-8",
            )
            (case_dir / "manifest.toml").write_text(
                'id = "values.bad"\nmodules = ["Case.bas"]\nentry = "Case.Probe"\n'
                'profiles = ["vba71-win64-excel-en-US"]\nstage = "run"\ncapabilities = []\ninstruction_limit = 1000\n',
                encoding="utf-8",
            )
            (case_dir / "prediction.json").write_text(
                json.dumps({
                    "schema": 1,
                    "kind": "observation",
                    "case": "values.bad",
                    "profile": "vba71-win64-excel-en-US",
                    "outcome": "returned",
                    "result": {"type": "String", "value": "2|1"},
                }),
                encoding="utf-8",
            )
            with self.assertRaises(ValueError):
                bp.discover_cases(Path(tmp))


if __name__ == "__main__":
    unittest.main()
