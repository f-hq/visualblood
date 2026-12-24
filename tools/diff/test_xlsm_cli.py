#!/usr/bin/env python3
"""End-to-end test of `vb inspect`, `vb check` and `vb run` on a packed workbook.

Needs `target/vb`, which `make check` builds.
"""

from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

DIFF_DIR = Path(__file__).resolve().parent
REPO_ROOT = DIFF_DIR.parents[1]
for folder in (DIFF_DIR, REPO_ROOT / "tools" / "reference"):
    if str(folder) not in sys.path:
        sys.path.insert(0, str(folder))

import compare  # noqa: E402
import pack_xlsm  # noqa: E402

VB = REPO_ROOT / "target" / "vb"
PROBES = REPO_ROOT / "tests" / "probes" / "VbaProbes.bas"
HELLO = REPO_ROOT / "tests" / "examples" / "hello.bas"
PROFILE = "vba71-win64-excel-en-SG"
OBSERVATION = REPO_ROOT / "tests" / "probes" / "observations" / f"{PROFILE}.json"


@unittest.skipUnless(VB.is_file(), "target/vb is missing; run 'make check' first")
class XlsmCliTests(unittest.TestCase):
    def setUp(self) -> None:
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name)
        self.book = self.tmp / "probes.xlsm"
        pack_xlsm.pack_xlsm([PROBES], self.book)

    def vb(self, *args: object) -> subprocess.CompletedProcess[bytes]:
        return subprocess.run([str(VB), *map(str, args)], capture_output=True, timeout=20, check=False)

    def assert_matches_excel(self, output: bytes) -> None:
        reference = json.loads(OBSERVATION.read_text(encoding="utf-8"))
        report = compare.compare_records(
            reference,
            candidate_rows=output.decode("utf-8"),
            source_path=PROBES,
            expected_profile=PROFILE,
        )
        self.assertTrue(report["match"], report["diffs"] or report["errors"])
        self.assertEqual(report["counts"]["matched"], 12)
        self.assertEqual(report["counts"]["reference_rows"], 12)

    def test_run_matches_excel_on_all_probes(self) -> None:
        done = self.vb("run", self.book, "--entry", "VbaProbes.ProbeReport")
        self.assertEqual((done.returncode, done.stderr), (0, b""))
        self.assert_matches_excel(done.stdout)

    def test_run_from_a_docm_part_layout(self) -> None:
        """The project is found through relationships, not by a fixed Excel path."""
        document = self.tmp / "probes.docm"
        with zipfile.ZipFile(self.book) as book, zipfile.ZipFile(document, "w") as out:
            for name in book.namelist():
                data = book.read(name).replace(b"xl/", b"word/") if name.endswith((".rels", ".xml")) else book.read(name)
                out.writestr(name.replace("xl/", "word/"), data)
        done = self.vb("run", document, "--entry", "ProbeReport")
        self.assertEqual((done.returncode, done.stderr), (0, b""))
        self.assert_matches_excel(done.stdout)

    def test_inspect_reports_the_project_without_running_it(self) -> None:
        done = self.vb("inspect", self.book)
        self.assertEqual((done.returncode, done.stderr), (0, b""))
        lines = done.stdout.decode("utf-8").splitlines()
        self.assertIn("code page: 1252", lines)
        size = len(PROBES.read_bytes().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n"))
        self.assertIn(f"module: standard {size} bytes VbaProbes", lines)
        self.assertNotIn(b"uninitialized", done.stdout)
        self.assertEqual(done.stdout, self.vb("inspect", self.book).stdout)

    def test_inspect_reads_a_bare_project_part(self) -> None:
        part = self.tmp / "vbaProject.bin"
        with zipfile.ZipFile(self.book) as book:
            part.write_bytes(book.read("xl/vbaProject.bin"))
        self.assertEqual(self.vb("inspect", part).stdout, self.vb("inspect", self.book).stdout)

    def test_check_accepts_the_workbook(self) -> None:
        done = self.vb("check", self.book)
        self.assertEqual((done.returncode, done.stdout, done.stderr), (0, b"", b""))

    def test_all_modules_form_one_project(self) -> None:
        both = self.tmp / "both.xlsm"
        pack_xlsm.pack_xlsm([PROBES, HELLO], both)
        self.assertEqual(self.vb("run", both).stdout, b"Hello, Visual Blood\n")
        self.assert_matches_excel(self.vb("run", both, "--entry", "ProbeReport").stdout)
        self.assert_matches_excel(self.vb("run", both, "--module", "VbaProbes", "--entry", "ProbeReport").stdout)

    def test_conformance_cases_with_classes_run_from_a_workbook(self) -> None:
        cases = REPO_ROOT / "tests" / "conformance"
        rows = json.loads((cases / "observations" / f"{PROFILE}.json").read_text(encoding="utf-8"))["result"]["rows"]
        excel = dict(row.split("|", 1) for row in rows)
        for name in ("properties", "terminate-order", "late-binding"):
            with self.subTest(case=name):
                book = self.tmp / f"{name}.xlsm"
                pack_xlsm.pack_xlsm(sorted((cases / "classes" / name).glob("*.[bc][al]s")), book)
                done = self.vb("run", book, "--entry", "Case.Probe")
                self.assertEqual((done.returncode, done.stderr), (0, b""))
                self.assertEqual(done.stdout.decode("utf-8"), excel[f"classes.{name}"] + "\n")
                self.assertIn(b"module: class ", self.vb("inspect", book).stdout)

    def test_damaged_and_macro_free_files_are_refused(self) -> None:
        cut = self.tmp / "cut.xlsm"
        cut.write_bytes(self.book.read_bytes()[:-200])
        plain = self.tmp / "plain.xlsm"
        with zipfile.ZipFile(self.book) as book, zipfile.ZipFile(plain, "w") as out:
            for item in book.namelist():
                if item == "xl/_rels/workbook.xml.rels":
                    out.writestr(item, b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
                else:
                    out.writestr(item, book.read(item))
        for path in (cut, plain):
            for command in ("inspect", "check", "run"):
                done = self.vb(command, path)
                self.assertEqual((done.returncode, done.stdout), (3, b""), (command, path.name))
        self.assertIn(b"no VBA project", self.vb("run", plain).stderr)


if __name__ == "__main__":
    unittest.main()
