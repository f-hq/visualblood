#!/usr/bin/env python3
"""Unit tests for tools/diff/check_portable_parity.py. Nothing is built or run."""

from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest

DIFF_DIR = Path(__file__).resolve().parent
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import check_portable_parity as parity  # noqa: E402
from check_portable_parity import Program, Result  # noqa: E402

GOOD = Program("good", "M.F", 10, ("M.bas",), b"3|7")
BAD = Program("bad", "F", 10, ("B.bas",), None, 4)


def agreeing() -> dict[str, dict[str, Result]]:
    one = {"good": Result(0, b"3|7\n", b""), "bad": Result(4, b"", b"B.bas:1:1: x\n")}
    return {"first": dict(one), "second": dict(one)}


class ParityTests(unittest.TestCase):
    def problems(self, results: dict[str, dict[str, Result]]) -> list[str]:
        return parity.find_mismatches([GOOD, BAD], results)

    def test_equal_results_have_no_mismatch(self) -> None:
        self.assertEqual(self.problems(agreeing()), [])

    def test_any_differing_byte_is_found(self) -> None:
        for name, wrong in (
            ("good", Result(0, b"3|8\n", b"")),
            ("good", Result(0, b"3|7", b"")),
            ("good", Result(0, b"3|7\n", b"note\n")),
            ("good", Result(4, b"3|7\n", b"")),
            ("bad", Result(4, b"", b"B.bas:1:2: x\n")),
            ("bad", Result(5, b"", b"B.bas:1:1: x\n")),
        ):
            results = agreeing()
            results["second"][name] = wrong
            found = self.problems(results)
            self.assertTrue(found and all(line.startswith(f"second: {name}:") for line in found), (wrong, found))

    def test_a_mistake_that_all_builds_share_is_found(self) -> None:
        results = agreeing()
        for by_name in results.values():
            by_name["good"] = Result(0, b"3|8\n", b"")
        self.assertEqual(len(self.problems(results)), 2)

    def test_a_missing_or_unknown_program_is_found(self) -> None:
        results = agreeing()
        results["second"]["other"] = results["second"].pop("good")
        self.assertEqual(self.problems(results), ["second: other was not in the plan", "second: good has no result"])

    def test_a_report_keeps_every_byte(self) -> None:
        report = parity.parse_report("a\t0\t610d0a00\t\nb\t4\t\tc3b6\n")
        self.assertEqual(report, {"a": Result(0, b"a\r\n\0", b""), "b": Result(4, b"", "ö".encode())})
        with self.assertRaises(ValueError):
            parity.parse_report("a\t0\t\t\na\t0\t\t\n")

    def test_the_plan_holds_every_recorded_case(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            programs = parity.collect_programs(Path(folder))
        cases = [p for p in programs if p.wanted is not None]
        self.assertEqual(programs[0].name, "probes")
        self.assertEqual(programs[0].wanted.count(b"\r\n"), 12)
        self.assertGreaterEqual(len(cases), 108)
        self.assertEqual(len({p.name for p in programs}), len(programs))
        self.assertTrue(any("\tclass\t" in p.plan_line() for p in cases))
        self.assertEqual({p.wanted_status for p in programs if p.wanted is None}, {3, 4, 5, 6})

    def test_a_plan_refuses_a_separator_in_a_field(self) -> None:
        with self.assertRaises(ValueError):
            Program("a\tb", "F", 1, ("M.bas",)).plan_line()


if __name__ == "__main__":
    unittest.main()
