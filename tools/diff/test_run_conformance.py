#!/usr/bin/env python3
"""Unit tests for tools/diff/run_conformance.py. A stub stands in for vb."""

from __future__ import annotations

import contextlib
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest

DIFF_DIR = Path(__file__).resolve().parent
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import run_conformance as rc  # noqa: E402

CORPUS = rc.REPO_ROOT / "tests" / "conformance"
OBSERVATION = CORPUS / "observations" / f"{rc.DEFAULT_PROFILE}.json"


class RunConformanceTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.tmp = Path(self._tmp.name)
        self.record = json.loads(OBSERVATION.read_text(encoding="utf-8"))
        answers = {row.split("|", 1)[0]: row.split("|", 1)[1] for row in self.record["result"]["rows"]}
        self.total = len(answers)
        (self.tmp / "answers.json").write_text(json.dumps(answers), encoding="utf-8")

    def stub(self, body: str = "") -> Path:
        """An executable that answers each case from the observation itself."""
        path = self.tmp / "vb"
        path.write_text(
            f"#!{sys.executable}\n"
            "import json, pathlib, sys\n"
            f"answers = json.loads(pathlib.Path({str(self.tmp / 'answers.json')!r}).read_text())\n"
            "case = '.'.join(pathlib.Path(sys.argv[2]).parts[-3:-1])\n"
            "answer = answers[case]\n"
            f"{body}\n"
            "print(answer)\n",
            encoding="utf-8",
        )
        path.chmod(0o755)
        return path

    def known(self, **entries: str) -> str:
        """A known-differences file for cases written as `calls__byref_direct`."""
        path = self.tmp / "known.json"
        cases = {name.replace("__", ".").replace("_", "-"): {"vb": vb, "reason": "why"} for name, vb in entries.items()}
        path.write_text(json.dumps(cases), encoding="utf-8")
        return str(path)

    def run_main(self, vb: Path, *extra: str) -> tuple[int, str, str]:
        if "--known" not in extra:
            extra = (*extra, "--known", self.known())
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = rc.main(["--vb", str(vb), *extra])
        return code, out.getvalue(), err.getvalue()

    def test_all_matching(self) -> None:
        code, out, _ = self.run_main(self.stub())
        self.assertEqual(code, 0)
        self.assertIn(f"{self.total}/{self.total} cases match", out)

    def test_one_difference_fails(self) -> None:
        code, out, _ = self.run_main(self.stub("if case == 'calls.byref-direct': answer = '3|10'"))
        self.assertEqual(code, 1)
        self.assertIn("DIFF     calls.byref-direct: expected '3|11', got '3|10'", out)
        self.assertIn(f"{self.total - 1}/{self.total} cases match", out)

    def test_failing_process_is_an_error(self) -> None:
        code, out, _ = self.run_main(self.stub("if case == 'calls.byval-copy': sys.exit('boom')"))
        self.assertEqual(code, 1)
        self.assertIn("ERROR    calls.byval-copy", out)
        self.assertIn("boom", out)

    def test_known_difference_passes_but_does_not_match(self) -> None:
        vb = self.stub("if case == 'calls.byref-direct': answer = '3|10'")
        code, out, _ = self.run_main(vb, "--known", self.known(calls__byref_direct="3|10"))
        self.assertEqual(code, 0)
        self.assertIn("KNOWN    calls.byref-direct", out)
        self.assertIn(f"{self.total - 1}/{self.total} cases match", out)
        self.assertIn("1 known differences, 0 unexpected", out)

    def test_known_failure_is_identified_by_its_code(self) -> None:
        vb = self.stub("if case == 'calls.byref-direct': print('m:1:1: [bind/VB2920] x', file=sys.stderr); sys.exit(6)")
        code, _, _ = self.run_main(vb, "--known", self.known(calls__byref_direct="exit 6 VB2920"))
        self.assertEqual(code, 0)
        code, _, _ = self.run_main(vb, "--known", self.known(calls__byref_direct="exit 6 VB2921"))
        self.assertEqual(code, 1)

    def test_changed_known_difference_fails(self) -> None:
        vb = self.stub("if case == 'calls.byref-direct': answer = '3|9'")
        code, out, _ = self.run_main(vb, "--known", self.known(calls__byref_direct="3|10"))
        self.assertEqual(code, 1)
        self.assertIn("DIFF     calls.byref-direct", out)

    def test_fixed_or_unknown_entries_fail(self) -> None:
        code, out, _ = self.run_main(self.stub(), "--known", self.known(calls__byref_direct="3|10"))
        self.assertEqual(code, 1)
        self.assertIn("FIXED    calls.byref-direct", out)
        code, out, _ = self.run_main(self.stub(), "--known", self.known(calls__gone="3|10"))
        self.assertEqual(code, 1)
        self.assertIn("STALE    calls.gone", out)

    def test_stale_observation_is_refused(self) -> None:
        self.record["source"]["canonical_sha256"] = "0" * 64
        stale = self.tmp / "stale.json"
        stale.write_text(json.dumps(self.record), encoding="utf-8")
        code, out, err = self.run_main(self.stub(), "--reference", str(stale))
        self.assertEqual(code, 2)
        self.assertIn("stale observation", err)
        self.assertEqual(out, "")


if __name__ == "__main__":
    unittest.main()
