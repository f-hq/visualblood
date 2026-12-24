#!/usr/bin/env python3
"""Tests for bench/cases/vbgrep and tools/bench/run_vbgrep_bench.py."""

from __future__ import annotations

from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

BENCH_DIR = Path(__file__).resolve().parent
if str(BENCH_DIR) not in sys.path:
    sys.path.insert(0, str(BENCH_DIR))

import run_vbgrep_bench as bench  # noqa: E402

VB = bench.REPO_ROOT / "target" / "vb"
MANIFEST = bench.load_manifest()


class VbGrepTests(unittest.TestCase):
    def setUp(self) -> None:
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.log = Path(tmp.name) / "log.txt"

    def counts(self, text: str, needle: str) -> dict[str, str]:
        """Output of every installed program for one text."""
        self.log.write_bytes(text.encode("utf-8"))
        tools = bench.find_rivals(self.log, needle, MANIFEST)
        if VB.is_file():
            tools.append(bench.visual_blood(self.log, needle, MANIFEST, VB))
        return {
            t.key: subprocess.run(t.command, capture_output=True, text=True, timeout=30, check=False).stdout.strip()
            for t in tools
        }

    @unittest.skipUnless(VB.is_file(), "target/vb is missing; run 'make check' first")
    def test_all_programs_count_the_same_lines(self) -> None:
        for text, needle, expected in [
            ("a X\nb\nX c X\n", "X", 2),
            ("X\nX", "X", 2),
            ("one\r\ntwo X\r\n", "X", 1),
            ("\n\nX\n\n", "X", 1),
            ("aaaa\naa\n", "aa", 2),
            ("ä😀X\n😀😀\nüX\n", "X", 2),
            ("ä😀X\n😀😀\nüX\n", "😀", 2),
            (bench.load_generator().generate(3000).decode("ascii"), "NEEDLE_A", 4),
        ]:
            with self.subTest(text=text[:20], needle=needle):
                counts = self.counts(text, needle)
                self.assertEqual(set(counts.values()), {str(expected)}, counts)

    def test_generator_matches_the_shape_in_the_manifest(self) -> None:
        generator = bench.load_generator()
        self.assertEqual(generator.LINES, MANIFEST["n"])
        self.assertEqual(generator.NEEDLE, MANIFEST["needle"])
        self.assertEqual(-(-generator.LINES // generator.NEEDLE_EVERY), int(MANIFEST["expected_checksum"]))
        first = generator.generate(2).decode("ascii").splitlines()
        self.assertEqual(len(first), 2)
        self.assertTrue(first[0].endswith(" NEEDLE_A"))
        self.assertNotIn("NEEDLE_A", first[1])

    def test_a_wrong_count_gets_no_ratio(self) -> None:
        args = bench.build_parser().parse_args(["--pairs", "1"])
        right = bench.Tool("a", "a", "1", (sys.executable, "-c", "print(502)"))
        wrong = bench.Tool("b", "b", "1", (sys.executable, "-c", "print(503)"))
        receipt = bench.compare(right, wrong, MANIFEST, args)
        self.assertNotEqual(receipt["status"], "ok")
        self.assertIsNone(receipt["summary"])


if __name__ == "__main__":
    unittest.main()
