#!/usr/bin/env python3
"""Unit tests validating extracted Microsoft COM type library JSON snapshots."""

from __future__ import annotations

import json
from pathlib import Path
import unittest

TYPELIBS_DIR = Path(__file__).resolve().parent / "typelibs"
REQUIRED_FILES = {
    "word16.json": "Word",
    "excel16.json": "Excel",
    "office16.json": "Office",
    "vbide.json": "VBIDE",
    "msforms.json": "MSForms",
    "scripting.json": "Scripting",
    "vbscript_regexp55.json": "VBScript_RegExp_55",
    "msxml2.json": "MSXML2",
    "msxml3.json": "MSXML2",
    "adodb.json": "ADODB",
    "cdo.json": "CDO",
    "winhttp.json": "WinHttp",
    "shell32.json": "Shell32",
    "shdocvw.json": "SHDocVw",
    "wshom.json": "IWshRuntimeLibrary",
    "stdole.json": "stdole",
    "mshtml.json": "MSHTML",
    "dao.json": "DAO",
    "outlook16.json": "Outlook",
    "powerpoint16.json": "PowerPoint",
    "access16.json": "Access",
    "adox.json": "ADOX",
    "speechlib.json": "SpeechLib",
    "wbemscripting.json": "WbemScripting",
    "wia.json": "WIA",
    "wuapilib.json": "WUApiLib",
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

            creatable = data["creatable"]
            self.assertIsInstance(creatable, list)
            self.assertEqual(creatable, sorted(creatable, key=str.lower))
            self.assertEqual(len(creatable), len({c.lower() for c in creatable}))
            type_set_lower = {t.lower() for t in types}
            for cname in creatable:
                self.assertIn(cname.lower(), type_set_lower, f"{filename}: creatable {cname!r} missing from types")

            aliases = data.get("aliases", {})
            self.assertIsInstance(aliases, dict)
            anames = list(aliases.keys())
            self.assertEqual(anames, sorted(anames, key=str.lower))
            self.assertEqual(len(anames), len({a.lower() for a in anames}))
            for aname, target in aliases.items():
                self.assertTrue(aname and not aname.startswith("_"), f"{filename}: unexpected alias {aname!r}")
                self.assertIsInstance(target, str)
                self.assertTrue(target, f"{filename}: empty alias target for {aname!r}")

            globals_list = data["globals"]
            self.assertIsInstance(globals_list, list)
            gnames = [g["name"] for g in globals_list]
            self.assertEqual(gnames, sorted(gnames, key=str.lower))
            self.assertEqual(len(gnames), len({g.lower() for g in gnames}))
            for g in globals_list:
                self.assertIn(g["kind"], ("method", "property"))
                self.assertIsInstance(g["return_type"], str)
                self.assertTrue(g["return_type"])
                if "accessors" in g:
                    acc = g["accessors"]
                    self.assertIsInstance(acc, list)
                    self.assertEqual(acc, sorted(set(acc)))
                    for a in acc:
                        self.assertIn(a, ("get", "put", "putref"))

            events = data.get("events", {})
            self.assertIsInstance(events, dict)
            src_names = list(events.keys())
            self.assertEqual(src_names, sorted(src_names, key=str.lower))
            for cls_name, src_info in events.items():
                self.assertIsInstance(src_info["interface"], str)
                self.assertTrue(src_info["interface"])
                ev_map = src_info["events"]
                self.assertIsInstance(ev_map, dict)
                ev_names = list(ev_map.keys())
                self.assertEqual(ev_names, sorted(ev_names, key=str.lower))
                for ev_name, params in ev_map.items():
                    self.assertIsInstance(params, list, f"{filename}: {cls_name}.{ev_name} params not list")
                    for pm in params:
                        self.assertIsInstance(pm["name"], str)
                        self.assertIsInstance(pm["type"], str)
                        self.assertIsInstance(pm["by_ref"], bool)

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
        self.assertIn("MsoRGBType", o["types"])
        self.assertEqual(o["aliases"]["MsoRGBType"], "Long")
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

    def test_expanded_office_and_com_snapshots(self) -> None:
        vbide = _load_no_duplicate_keys(TYPELIBS_DIR / "vbide.json")
        for name in ("VBProject", "VBComponent"):
            self.assertIn(name, vbide["types"])

        msforms = _load_no_duplicate_keys(TYPELIBS_DIR / "msforms.json")
        for name in ("UserForm", "ReturnInteger", "ListBox"):
            self.assertIn(name, msforms["types"])

        excel = _load_no_duplicate_keys(TYPELIBS_DIR / "excel16.json")
        for name in ("Application", "Workbook"):
            self.assertIn(name, excel["types"])
        excel_globals = {g["name"]: g["return_type"] for g in excel["globals"]}
        self.assertEqual(excel_globals["Workbooks"], "Workbooks")
        self.assertEqual(excel_globals["ActiveWorkbook"], "Workbook")
        self.assertEqual(excel_globals["ActiveSheet"], "Object")
        self.assertEqual(excel_globals["ThisWorkbook"], "Workbook")
        self.assertEqual(excel["enums"]["XlDirection"]["xlUp"], -4162)

        msxml = _load_no_duplicate_keys(TYPELIBS_DIR / "msxml2.json")
        for name in ("DOMDocument60", "ServerXMLHTTP60"):
            self.assertIn(name, msxml["types"])

        msxml3 = _load_no_duplicate_keys(TYPELIBS_DIR / "msxml3.json")
        for name in ("DOMDocument", "ServerXMLHTTP", "XMLHTTP"):
            self.assertIn(name, msxml3["types"])
        for ename, members3 in msxml3["enums"].items():
            members6 = msxml["enums"].get(ename, {})
            for mname, mval in members3.items():
                if mname in members6:
                    self.assertEqual(members6[mname], mval, f"MSXML2 enum mismatch {ename}.{mname}")

        adodb = _load_no_duplicate_keys(TYPELIBS_DIR / "adodb.json")
        for name in ("Stream", "Connection", "Recordset", "Command"):
            self.assertIn(name, adodb["types"])
        self.assertEqual(adodb["enums"]["StreamTypeEnum"]["adTypeBinary"], 1)
        self.assertEqual(adodb["enums"]["StreamTypeEnum"]["adTypeText"], 2)

        cdo = _load_no_duplicate_keys(TYPELIBS_DIR / "cdo.json")
        for name in ("Configuration", "Message"):
            self.assertIn(name, cdo["types"])
        cdo_strs = cdo.get("string_constants", {})
        self.assertEqual(
            cdo_strs.get("cdoSendUsingMethod"),
            "http://schemas.microsoft.com/cdo/configuration/sendusing",
        )
        self.assertEqual(
            cdo_strs.get("cdoSMTPServer"),
            "http://schemas.microsoft.com/cdo/configuration/smtpserver",
        )

        winhttp = _load_no_duplicate_keys(TYPELIBS_DIR / "winhttp.json")
        self.assertIn("WinHttpRequest", winhttp["types"])

        shell32 = _load_no_duplicate_keys(TYPELIBS_DIR / "shell32.json")
        for name in ("Shell", "Folder", "FolderItem"):
            self.assertIn(name, shell32["types"])

        shdocvw = _load_no_duplicate_keys(TYPELIBS_DIR / "shdocvw.json")
        for name in ("InternetExplorer", "WebBrowser"):
            self.assertIn(name, shdocvw["types"])

        wshom = _load_no_duplicate_keys(TYPELIBS_DIR / "wshom.json")
        for name in ("WshShell", "WshNetwork"):
            self.assertIn(name, wshom["types"])

        stdole = _load_no_duplicate_keys(TYPELIBS_DIR / "stdole.json")
        for name in ("IPicture", "IPictureDisp", "IFont", "StdPicture", "StdFont"):
            self.assertIn(name, stdole["types"])

        mshtml = _load_no_duplicate_keys(TYPELIBS_DIR / "mshtml.json")
        for name in ("HTMLDocument", "HTMLAnchorElement", "IHTMLElement"):
            self.assertIn(name, mshtml["types"])

    def test_creatable_coclasses_and_global_accessors(self) -> None:
        w = _load_no_duplicate_keys(TYPELIBS_DIR / "word16.json")
        self.assertIn("Application", w["creatable"])
        self.assertNotIn("Range", w["creatable"])
        w_globals = {g["name"]: g for g in w["globals"]}
        self.assertEqual(w_globals["ActiveDocument"]["accessors"], ["get"])
        self.assertEqual(w_globals["CustomizationContext"]["accessors"], ["get", "put"])
        self.assertEqual(w_globals["StatusBar"]["accessors"], ["put"])

        s = _load_no_duplicate_keys(TYPELIBS_DIR / "scripting.json")
        self.assertIn("Dictionary", s["creatable"])

        excel = _load_no_duplicate_keys(TYPELIBS_DIR / "excel16.json")
        self.assertIn("Application", excel["creatable"])

        msxml = _load_no_duplicate_keys(TYPELIBS_DIR / "msxml2.json")
        self.assertIn("DOMDocument60", msxml["creatable"])

    def test_com_event_interfaces_and_signatures(self) -> None:
        w = _load_no_duplicate_keys(TYPELIBS_DIR / "word16.json")
        self.assertEqual(w["events"]["Document"]["interface"], "DocumentEvents2")
        self.assertIn("Open", w["events"]["Document"]["events"])
        self.assertEqual(w["events"]["Document"]["events"]["Open"], [])
        self.assertEqual(w["events"]["Application"]["interface"], "ApplicationEvents4")
        dbs = w["events"]["Application"]["events"]["DocumentBeforeSave"]
        dbs_by_name = {p["name"]: p for p in dbs}
        self.assertEqual(dbs_by_name["Doc"]["type"], "Document")
        self.assertEqual(dbs_by_name["SaveAsUI"]["by_ref"], True)
        self.assertEqual(dbs_by_name["Cancel"]["type"], "Boolean")
        self.assertEqual(dbs_by_name["Cancel"]["by_ref"], True)

        excel = _load_no_duplicate_keys(TYPELIBS_DIR / "excel16.json")
        self.assertEqual(excel["events"]["Workbook"]["interface"], "WorkbookEvents")
        self.assertIn("Open", excel["events"]["Workbook"]["events"])
        self.assertEqual(excel["events"]["Worksheet"]["interface"], "DocEvents")
        chg = excel["events"]["Worksheet"]["events"]["Change"]
        self.assertEqual(chg, [{"name": "Target", "type": "Range", "by_ref": False}])

        msforms = _load_no_duplicate_keys(TYPELIBS_DIR / "msforms.json")
        self.assertEqual(msforms["events"]["UserForm"]["interface"], "FormEvents")
        self.assertIn("Click", msforms["events"]["UserForm"]["events"])


if __name__ == "__main__":
    unittest.main()
