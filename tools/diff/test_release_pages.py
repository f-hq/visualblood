#!/usr/bin/env python3
"""Unit tests for tools/check_examples.py and tools/check_licenses.py."""

from __future__ import annotations

import hashlib
from pathlib import Path
import sys
import tempfile
import unittest

TOOLS_DIR = Path(__file__).resolve().parents[1]
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import check_examples  # noqa: E402
import check_licenses  # noqa: E402

LOCK = 'LockedDep {\n      name: "zip"\n      version: "0.1.0"\n      commit: "abc"\n    }\n'


class ExampleTests(unittest.TestCase):
    def test_commands_and_outputs_are_read(self) -> None:
        page = "x\n```console\n$ one\n$ two 'a'\nout\n\nmore\n[exit 3]\n```\n```sh\n$ not this\n```\n```console\n$ three\n```\n"
        self.assertEqual(
            check_examples.read_examples(page), [("one", ""), ("two 'a'", "out\n\nmore\n[exit 3]\n"), ("three", "")]
        )
        with self.assertRaises(ValueError):
            check_examples.read_examples("```console\nno command\n```\n")

    def test_output_errors_and_exit_code_count(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            self.assertEqual(check_examples.run("printf a; echo b >&2; exit 4", Path(folder)), "ab\n[exit 4]\n")
            self.assertEqual(check_examples.run("printf a", Path(folder)), "a\n")
            self.assertEqual(check_examples.run("true", Path(folder)), "")

    def test_the_page_shows_every_kind_of_file(self) -> None:
        commands = "\n".join(c for c, _ in check_examples.read_examples(check_examples.PAGE.read_text(encoding="utf-8")))
        for word in (".bas", ".cls", ".xlsm", ".docm", ".vbp", ".vbs", "--dialect", "--target", "--arg-file", "vb inspect"):
            self.assertIn(word, commands)


class LicenseTests(unittest.TestCase):
    def test_what_is_missing_or_changed_is_found(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            home = Path(folder)
            rows = []
            for name in check_licenses.NOTICES:
                (home / name).write_text(name)
                rows.append(f"| `{name}` | `{hashlib.sha256(name.encode()).hexdigest()}` |")
            page = "`zip` abc\n" + "\n".join(rows)
            crate = 'name = "visualblood"\n'
            self.assertEqual(check_licenses.find_problems(page, [LOCK], crate, home), [])
            self.assertEqual(len(check_licenses.find_problems(page.replace("`zip`", ""), [LOCK], crate, home)), 1)
            self.assertEqual(len(check_licenses.find_problems(page, [LOCK.replace("abc", "abd")], crate, home)), 1)
            self.assertEqual(len(check_licenses.find_problems(page, [LOCK], crate + 'name = "serde"\n', home)), 1)
            self.assertEqual(len(check_licenses.find_problems(page, [""], crate, home)), 1)
            (home / "LICENSE").write_text("other")
            self.assertEqual(len(check_licenses.find_problems(page, [LOCK], crate, home)), 1)


if __name__ == "__main__":
    unittest.main()
