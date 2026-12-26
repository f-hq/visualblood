#!/usr/bin/env python3
"""Unit tests validating extracted Microsoft COM type library JSON snapshots."""

from __future__ import annotations

import json
from pathlib import Path
import unittest

TYPELIBS_DIR = Path(__file__).resolve().parent / "typelibs"
REQUIRED_FILES = {
    "word16.json": "Word",
    "office16.json": "Office",
    "scripting.json": "Scripting",
    "vbscript_regexp55.json": "VBScript_RegExp_55",
}
FORBIDDEN_TOKENS = ("c:\\", "/home/", "/users/", "appdata\\local")


def _load_no_duplicate_keys(path: Path) -> dict:
    def reject_dups(pairs: list[tuple[str, object]]) -> dict:
        out: dict[str, object] = {}
        for key, value in pairs:
            if key in out:
                raise AssertionError(f"{path.name}: duplicate JSON key {key!r}")
            out[key] = value
        return out

    return json.loads(path.read_text(encoding="utf-8"), object_pairs_hook=reject_dups)


class TypeLibSnapshotTests(unittest.TestCase):
    def test_all_snapshots_have_valid_schema_and_no_local_paths(self) -> None:
        for filename, expected_lib in REQUIRED_FILES.items():
            path = TYPELIBS_DIR / filename
            self.assertTrue(path.is_file(), f"Missing {path}")

            raw = path.read_text(encoding="utf-8")
            lowered = raw.lower()
            for token in FORBIDDEN_TOKENS:
                self.assertNotIn(token, lowered, f"{filename} leaked local path token {token!r}")

            data = _load_no_duplicate_keys(path)
            self.assertEqual(data["schema"], 1)
            self.assertEqual(data["library"], expected_lib)

            ver = data["version"]
            self.assertIsInstance(ver["major"], int)
            self.assertIsInstance(ver["minor"], int)
            self.assertIsInstance(ver["product_version"], str)
            self.assertTrue(ver["product_version"])

            types = data["types"]
            self.assertIsInstance(types, list)
            self.assertEqual(types, sorted(types, key=str.lower))
            self.assertEqual(len(types), len({t.lower() for t in types}))
            for tname in types:
                self.assertTrue(tname and not tname.startswith("_"), f"{filename}: unexpected type {tname!r}")

            globals_list = data["globals"]
            self.assertIsInstance(globals_list, list)
            gnames = [g["name"] for g in globals_list]
            self.assertEqual(gnames, sorted(gnames, key=str.lower))
            self.assertEqual(len(gnames), len({g.lower() for g in gnames}))
            for g in globals_list:
                self.assertIn(g["kind"], ("method", "property"))
                self.assertIsInstance(g["return_type"], str)
                self.assertTrue(g["return_type"])

            enums = data["enums"]
            self.assertIsInstance(enums, dict)
            enum_names = list(enums.keys())
            self.assertEqual(enum_names, sorted(enum_names, key=str.lower))
            for ename, members in enums.items():
                self.assertIsInstance(members, dict)
                mnames = list(members.keys())
                self.assertEqual(mnames, sorted(mnames, key=str.lower))
                for mname, mval in members.items():
                    self.assertIsInstance(mval, int, f"{filename}: {ename}.{mname} not int")
                    self.assertNotIsInstance(mval, bool, f"{filename}: {ename}.{mname} is bool")
                    self.assertGreaterEqual(mval, -2_147_483_648)
                    self.assertLessEqual(mval, 2_147_483_647)

    def test_word16_official_types_globals_and_constants(self) -> None:
        w = _load_no_duplicate_keys(TYPELIBS_DIR / "word16.json")
        type_set = set(w["types"])
        for name in (
            "Document",
            "Range",
            "Selection",
            "ContentControl",
            "Style",
            "Shape",
            "Paragraph",
            "Table",
            "Font",
            "Find",
        ):
            self.assertIn(name, type_set)

        globals_map = {g["name"]: g["return_type"] for g in w["globals"]}
        for name, expected_ret in (
            ("ActiveDocument", "Document"),
            ("Selection", "Selection"),
            ("Application", "Application"),
            ("Documents", "Documents"),
            ("Options", "Options"),
            ("ActiveWindow", "Window"),
            ("NormalTemplate", "Template"),
            ("Templates", "Templates"),
            ("System", "System"),
            ("CustomizationContext", "Object"),
            ("ActivePrinter", "String"),
        ):
            self.assertIn(name, globals_map)
            self.assertEqual(globals_map[name], expected_ret)

        self.assertEqual(w["enums"]["WdStyleType"]["wdStyleTypeParagraph"], 1)
        self.assertEqual(w["enums"]["WdReplace"]["wdReplaceAll"], 2)
        self.assertEqual(w["enums"]["WdSaveFormat"]["wdFormatXMLDocument"], 12)

    def test_office16_scripting_and_regexp_snapshots(self) -> None:
        o = _load_no_duplicate_keys(TYPELIBS_DIR / "office16.json")
        self.assertIn("IRibbonControl", o["types"])
        self.assertEqual(o["enums"]["MsoTriState"]["msoTrue"], -1)
        self.assertEqual(o["enums"]["MsoTriState"]["msoFalse"], 0)

        s = _load_no_duplicate_keys(TYPELIBS_DIR / "scripting.json")
        self.assertIn("Dictionary", s["types"])
        self.assertIn("FileSystemObject", s["types"])
        self.assertEqual(s["enums"]["CompareMethod"]["BinaryCompare"], 0)
        self.assertEqual(s["enums"]["CompareMethod"]["TextCompare"], 1)

        r = _load_no_duplicate_keys(TYPELIBS_DIR / "vbscript_regexp55.json")
        for name in ("RegExp", "Match", "MatchCollection"):
            self.assertIn(name, r["types"])


if __name__ == "__main__":
    unittest.main()
