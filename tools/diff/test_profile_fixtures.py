#!/usr/bin/env python3
"""Run the fixtures of the other dialects and targets through `target/vb`.

No Microsoft product stands behind these expectations: no 32-bit Office, VBA 6 or VB6 is
at hand. They follow Microsoft's documentation, and what differs from the 64-bit profile
is stated in `tests/fixtures/profiles/expected.json`. The 64-bit column agrees with Excel.
"""

from __future__ import annotations

import json
from pathlib import Path
import re
import subprocess
import tempfile
import unittest

REPO_ROOT = Path(__file__).resolve().parents[2]
VB = REPO_ROOT / "target" / "vb"
FIXTURES = REPO_ROOT / "tests" / "fixtures"


def vb(*args: object) -> tuple[int, str, str]:
    done = subprocess.run([str(VB), *map(str, args)], capture_output=True, timeout=30, check=False)
    return done.returncode, done.stdout.decode("utf-8"), done.stderr.decode("utf-8")


@unittest.skipUnless(VB.is_file(), "target/vb is missing")
class ProfileFixtures(unittest.TestCase):
    def test_each_profile_accepts_and_refuses_what_it_should(self) -> None:
        folder = FIXTURES / "profiles"
        expected = json.loads((folder / "expected.json").read_text(encoding="utf-8"))
        self.assertEqual(sorted(expected), sorted(p.name for p in folder.glob("*.bas")))
        for name, by_profile in expected.items():
            for profile, wanted in by_profile.items():
                dialect, target = profile.split("-")
                with self.subTest(fixture=name, profile=profile):
                    code, out, err = vb("run", "--dialect", dialect, "--target", target, folder / name)
                    if re.fullmatch(r"VB\d{4}", wanted):
                        self.assertEqual((code, re.findall(r"/(VB\d{4})\]", err)[:1]), (3, [wanted]), err)
                        self.assertEqual(vb("check", "--dialect", dialect, "--target", target, folder / name)[0], 3)
                    else:
                        self.assertEqual((code, out, err), (0, wanted, ""))

    def test_the_default_profile_is_64_bit_vba(self) -> None:
        source = FIXTURES / "profiles" / "Portable.bas"
        self.assertEqual(vb("run", source), vb("run", "--dialect", "vba71", "--target", "win64", "--locale", "en-US", source))
        self.assertEqual(vb("run", "--locale", "en-SG", source)[0], 0)

    def test_a_call_of_native_code_stops_the_program(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "Call.bas"
            source.write_text(
                'Private Declare PtrSafe Function F Lib "example" () As Long\n'
                "Sub Main()\nOn Error Resume Next\nDebug.Print F()\nEnd Sub\n"
            )
            code, out, err = vb("run", source)
        self.assertEqual((code, out), (5, ""))
        self.assertIn("VB4001", err)

    def test_a_vb6_project_runs(self) -> None:
        project = FIXTURES / "vb6" / "Ledger.vbp"
        code, out, err = vb("run", project)
        self.assertEqual((code, out), (0, "trace: Ann has 2 entries\n\u20ac10.5\n"), err)
        self.assertIn("LedgerForm.frm' is left out", err)
        self.assertEqual(vb("check", project)[0], 0)
        self.assertEqual(vb("run", project, "--entry", "Money.Shown")[0], 3)

    def test_inspect_lists_a_vb6_project(self) -> None:
        code, out, err = vb("inspect", FIXTURES / "vb6" / "Ledger.vbp")
        self.assertEqual((code, err), (0, ""))
        self.assertEqual(
            out.splitlines(),
            [
                "project: Ledger",
                "profile: vb6-win32",
                "type: Exe",
                "startup: Sub Main",
                "modules: 3",
                "module: standard LedgerMain Main.bas",
                "module: standard Money lib/Money.bas",
                "module: class Account lib/Account.cls",
                "constant: TRACE = 1",
                "note: reference not loaded: OLE Automation",
                "note: control not loaded: EXAMPLE.OCX",
                "note: form not loaded: ui\\LedgerForm.frm",
            ],
        )

    def test_a_vb6_project_cannot_leave_its_folder(self) -> None:
        for command in ("inspect", "check", "run"):
            code, out, err = vb(command, FIXTURES / "vb6" / "Escape.vbp")
            self.assertEqual((code, out), (3, ""))
            self.assertIn("not a path inside the project folder", err)
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            (folder / "app").mkdir()
            (folder / "Secret.bas").write_text("Sub Main()\nEnd Sub\n")
            (folder / "app" / "Link.bas").symlink_to(folder / "Secret.bas")
            (folder / "app" / "lib").symlink_to(folder)
            for path in ("Link.bas", "lib\\Secret.bas"):
                (folder / "app" / "A.vbp").write_text(f"Type=Exe\nModule=A; {path}\n")
                code, out, err = vb("run", folder / "app" / "A.vbp")
                self.assertEqual((code, out), (3, ""))
                self.assertIn("symbolic link", err)

    def test_a_project_that_starts_with_a_form_does_not_run(self) -> None:
        project = FIXTURES / "vb6" / "FormStart.vbp"
        code, _, err = vb("run", project)
        self.assertEqual(code, 6)
        self.assertIn("starts with 'LedgerForm'", err)
        self.assertEqual(vb("check", project)[0], 0)
        self.assertEqual(vb("run", project, "--entry", "Main")[:2], (0, "\u20ac10.5\n"))


if __name__ == "__main__":
    unittest.main()
