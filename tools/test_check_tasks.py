#!/usr/bin/env python3
"""Tests of the watchdog and the comparison in check_tasks.py, with small Python programs as vb."""

from __future__ import annotations

from dataclasses import replace
import io
from pathlib import Path
import sys
import tempfile
import time
import unittest
import zipfile

sys.path.insert(0, str(Path(__file__).resolve().parent))

import check_tasks as tasks  # noqa: E402


def guarded(code: str, timeout: float = 5, max_rss_mib: float = 200) -> tasks.Outcome:
    return tasks.run_guarded([sys.executable, "-c", code], Path.cwd(), timeout, max_rss_mib)


class WatchdogTests(unittest.TestCase):
    def test_a_program_that_never_ends_is_killed(self) -> None:
        start = time.monotonic()
        got = guarded("import time\nprint('on', flush=True)\ntime.sleep(60)", timeout=0.5)
        self.assertLess(time.monotonic() - start, 5)
        self.assertEqual((got.killed, got.exit_code, got.stdout), ("killed after 0.5 seconds", None, "on\n"))

    def test_a_program_that_takes_the_memory_is_killed(self) -> None:
        got = guarded("import time\nb = []\nwhile True: b.append(b'x' * 20_000_000); time.sleep(0.02)")
        self.assertRegex(got.killed, r"^killed at \d+ MiB$")

    def test_a_short_peak_is_found_after_the_end(self) -> None:
        got = guarded("b'x' * 400_000_000", max_rss_mib=1000)
        self.assertGreater(got.peak_mib, 350)

    def test_a_flood_of_output_is_stopped(self) -> None:
        self.assertIn("too much", guarded("while True: print('x' * 100000)", max_rss_mib=1000).killed)

    def test_exit_code_and_both_texts(self) -> None:
        got = guarded("import sys\nprint('a')\nprint('b', file=sys.stderr)\nsys.exit(5)")
        self.assertEqual((got.exit_code, got.stdout, got.stderr, got.killed), (5, "a\n", "b\n", ""))


class ComparisonTests(unittest.TestCase):
    def test_every_difference_is_a_finding(self) -> None:
        with tempfile.TemporaryDirectory() as name:
            folder = Path(name)
            (folder / "stdout.txt").write_text("yes\n")
            task = tasks.Task("t", folder, ["run"], timeout=1, max_rss_mib=10)
            good = tasks.Outcome(0, "yes\n", "", 0.1, 5)
            self.assertEqual(tasks.problems(task, good), [])
            for change in ({"exit_code": 1}, {"stdout": "no\n"}, {"stderr": "x"}, {"seconds": 1.5}, {"peak_mib": 11.0}, {"killed": "killed", "exit_code": None}):
                self.assertEqual(len(tasks.problems(task, replace(good, **change))), 1, change)

    def test_a_manifest_with_a_wrong_field_is_refused(self) -> None:
        with tempfile.TemporaryDirectory() as name:
            for text in ('description = "d"\ncommand = ["run"]\ntimeout = 1\n', 'command = ["run"]\n'):
                (Path(name) / "manifest.toml").write_text(text)
                with self.assertRaises(ValueError):
                    tasks.load(Path(name))

    def test_damage_changes_only_what_it_names(self) -> None:
        packed = io.BytesIO()
        with zipfile.ZipFile(packed, "w") as z:
            z.writestr("a", b"12345")
            z.writestr("b", b"12345")
        broken = tasks.damaged(packed.getvalue(), {"member": "a", "at": 1, "bytes": "0000"})
        with zipfile.ZipFile(io.BytesIO(broken)) as z:
            self.assertEqual((z.read("a"), z.read("b")), (b"1\0\x0045", b"12345"))
        self.assertEqual(tasks.damaged(b"12345678", {"keep": 0.5}), b"1234")


if __name__ == "__main__":
    unittest.main()
