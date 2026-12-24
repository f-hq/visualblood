#!/usr/bin/env python3
"""Compare `UCase` and `LCase` with Excel and VBScript for the whole first Unicode plane.

`tests/fixtures/letters/pairs.json` is the table that both products gave.
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
import subprocess
import tempfile
import unittest

REPO_ROOT = Path(__file__).resolve().parents[2]
VB = REPO_ROOT / "target" / "vb"
FIXTURE = REPO_ROOT / "tests" / "fixtures" / "letters"


def load() -> dict:
    return json.loads((FIXTURE / "pairs.json").read_text(encoding="utf-8"))


def table(lines: list[str]) -> dict[str, str]:
    pairs = (pair.split(">") for line in lines for pair in line.split())
    return {chr(int(old, 16)): chr(int(new, 16)) for old, new in pairs}


class Letters(unittest.TestCase):
    def test_the_table_belongs_to_its_sources(self) -> None:
        for name, digest in load()["sources"].items():
            source = (FIXTURE / name).read_bytes().replace(b"\r\n", b"\n")
            self.assertEqual(hashlib.sha256(source).hexdigest(), digest, name)

    @unittest.skipUnless(VB.is_file(), "target/vb is missing")
    def test_every_character_changes_as_in_office(self) -> None:
        # Two characters outside of the first plane stay as they are, as in Excel.
        text = "".join(chr(c) for c in range(1, 0x10000) if not 0xD800 <= c < 0xE000) + "\U00010400\U00010428"
        record = load()
        for function, kind in (("UCase", "upper"), ("LCase", "lower")):
            wanted = text.translate(str.maketrans(table(record[kind])))
            self.assertNotEqual(wanted, text)
            for form in (function, function + "$"):
                with self.subTest(form=form), tempfile.TemporaryDirectory() as tmp:
                    source, argument = Path(tmp) / "Case.bas", Path(tmp) / "text.txt"
                    source.write_text(f"Function Run(ByVal t As String) As String\nRun = {form}(t)\nEnd Function\n")
                    argument.write_bytes(text.encode("utf-8"))
                    done = subprocess.run(
                        [VB, "run", source, "--entry", "Case.Run", "--arg-file", argument],
                        capture_output=True, timeout=30, check=False,
                    )
                    self.assertEqual((done.returncode, done.stderr), (0, b""))
                    self.assertTrue(done.stdout == (wanted + "\n").encode("utf-8"), f"{form} gives other letters")


if __name__ == "__main__":
    unittest.main()
