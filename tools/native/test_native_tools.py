#!/usr/bin/env python3
"""Tests of the parts of the native checks that need no compiler."""

from __future__ import annotations

from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parent))

import bundle  # noqa: E402
import check_native  # noqa: E402
import random_programs  # noqa: E402


class RandomProgramTests(unittest.TestCase):
    def test_a_seed_always_gives_the_same_program(self) -> None:
        self.assertEqual(random_programs.program(7), random_programs.program(7))
        self.assertNotEqual(random_programs.program(7)["Main.bas"], random_programs.program(8)["Main.bas"])

    def test_programs_use_every_kind_of_jump(self) -> None:
        text = "\n".join(random_programs.program(seed)["Main.bas"] for seed in range(60))
        for words in ("GoTo L", "Exit For", "Exit Do", "On Error GoTo Oops", "On Error Resume Next", "Resume Next", "Resume After", ": Resume\n", "Select Case", "For Each"):
            self.assertIn(words, text)


class CheckTests(unittest.TestCase):
    def test_arguments_go_to_the_build_or_to_the_program(self) -> None:
        given = ["a.bas", "--entry", "M.F", "--arg-file", "x.txt", "--arg", "--entry", "--max-instructions", "9", "--dialect", "vb6"]
        build, run = check_native.split_arguments(given)
        self.assertEqual(build, ["a.bas", "--entry", "M.F", "--dialect", "vb6"])
        self.assertEqual(run, ["--arg-file", "x.txt", "--arg", "--entry", "--max-instructions", "9"])

    def test_a_report_counts_and_shows_differences(self) -> None:
        report = check_native.Report()
        report.expect("same", 1, 1)
        report.expect("other", "a", "b")
        self.assertEqual((report.total, len(report.failures)), (2, 1))
        self.assertIn("other", report.failures[0])

    def test_the_main_of_a_bundle_picks_a_program_by_number(self) -> None:
        text = bundle.main_source(["p0", "p12"])
        self.assertIn('"12" => launch.run_native(rest, limits, |texts, chosen| p12.run(texts, chosen)),', text)
        self.assertEqual(text.count("{"), text.count("}"))


if __name__ == "__main__":
    unittest.main()
