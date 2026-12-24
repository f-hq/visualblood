#!/usr/bin/env python3
"""Unit tests for tools/diff/check_word_parity.py and the Word observation. Nothing is built."""

from __future__ import annotations

import copy
import json
from pathlib import Path
import re
import sys
import unittest

DIFF_DIR = Path(__file__).resolve().parent
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import check_word_parity as parity  # noqa: E402
import word_observation  # noqa: E402

FACTS = {
    "before": {"text": "ab\r", "bold": "---", "selection": [2, 2]},
    "answer": "x;",
    "after": {"text": "b\r", "bold": "b-", "selection": [1, 1]},
    "range": [0, 1],
    "reopened": {"text": "b\r", "bold": "b-"},
}


def mock_of(facts: dict) -> dict:
    return {name: copy.deepcopy(value) for name, value in facts.items() if name != "reopened"}


class CompareTests(unittest.TestCase):
    def test_equal_facts_match(self) -> None:
        self.assertEqual(parity.compare({"s": FACTS}, {"s": mock_of(FACTS)}, {}), ([], 1, 0))

    def test_each_fact_counts(self) -> None:
        for name, wrong in (
            ("answer", "y;"),
            ("range", [0, 2]),
            ("after", {"text": "b\r", "bold": "--", "selection": [1, 1]}),
            ("after", {"text": "b\r", "bold": "b-", "selection": [0, 0]}),
        ):
            lines, matched, unexpected = parity.compare({"s": FACTS}, {"s": {**mock_of(FACTS), name: wrong}}, {})
            self.assertEqual((matched, unexpected), (0, 1))
            self.assertIn(name, lines[0])

    def test_a_missing_fact_or_scenario_counts(self) -> None:
        mock = mock_of(FACTS)
        del mock["range"]
        self.assertEqual(parity.compare({"s": FACTS}, {"s": mock}, {})[1:], (0, 1))
        self.assertEqual(parity.compare({"s": FACTS}, {}, {})[1:], (0, 1))
        self.assertEqual(parity.compare({}, {"s": mock}, {})[1:], (0, 1))

    def test_a_known_difference_holds_only_for_its_exact_result(self) -> None:
        known = {"s": {"mock": {"answer": "y;"}, "reason": "why"}}
        different = {**mock_of(FACTS), "answer": "y;"}
        lines, matched, unexpected = parity.compare({"s": FACTS}, {"s": different}, known)
        self.assertEqual((lines, matched, unexpected), (["KNOWN    s: why"], 0, 0))
        self.assertEqual(parity.compare({"s": FACTS}, {"s": {**different, "answer": "z;"}}, known)[2], 1)
        self.assertEqual(parity.compare({"s": FACTS}, {"s": mock_of(FACTS)}, known)[2], 1, "fixed")
        self.assertEqual(parity.compare({}, {}, known)[2], 1, "stale")


class ObservationTests(unittest.TestCase):
    def test_the_observation_belongs_to_the_scenarios(self) -> None:
        observation = parity.load_observation(parity.OBSERVATION)
        ids = [scenario["id"] for scenario in word_observation.load_scenarios()]
        self.assertEqual(list(observation["scenarios"]), ids)
        self.assertEqual(observation["capture"]["repeats_verified"], 2)
        macro = observation["scenarios"]["macro"]["after"]
        self.assertEqual((macro["text"], macro["bold"]), ("Done\r", "bbbb-"))

    def test_the_observation_names_no_user_or_machine(self) -> None:
        text = parity.OBSERVATION.read_text(encoding="utf-8")
        self.assertIsNone(re.search(r"[A-Za-z]:\\\\|/home/|/Users/|@|\\\\\\\\", text))
        allowed = {
            "host_product", "office_file_version", "word_version", "word_build", "process_arch", "vba_engine_version",
            "os_version", "locale", "ui_language_lcid", "calendar", "time_zone",
        }
        self.assertEqual(set(json.loads(text)["reference"]), allowed)

    def test_the_macro_is_the_one_of_the_docs(self) -> None:
        page = (parity.REPO_ROOT / "docs" / "HOSTS.md").read_text(encoding="utf-8")
        snippet = re.search(r"```vb\n(Option Explicit\n.*?)```", page, re.DOTALL)
        self.assertEqual(snippet[1], (parity.HOST_DIR / "WordMacro.bas").read_text(encoding="utf-8"))

    def test_two_captures_must_agree(self) -> None:
        ids = [scenario["id"] for scenario in word_observation.load_scenarios()]
        capture = {
            "environment": {"process_arch": "x64", "locale": "en-US"},
            "reports": {name: "answer|0041" for name in ids},
            "repeat_id": "run-1",
            "captured_at_utc": "2026-01-01T00:00:00Z",
        }
        self.assertEqual(word_observation.make_observation([capture, capture])["profile"], "word-win64-en-US")
        other = copy.deepcopy(capture)
        other["reports"][ids[3]] = "answer|0042"
        with self.assertRaisesRegex(ValueError, ids[3]):
            word_observation.make_observation([capture, other])

    def test_text_survives_as_utf16_units(self) -> None:
        for text in ("a\U0001f600b\r", "\ud83d", ""):
            self.assertEqual(word_observation.from_hex(word_observation.to_hex(text)), text)


if __name__ == "__main__":
    unittest.main()
