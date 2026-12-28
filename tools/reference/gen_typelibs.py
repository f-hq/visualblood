#!/usr/bin/env python3
"""Generate pure-Blood TypeLibrary definitions from Microsoft typelib JSON snapshots.

Usage:
    python3 tools/reference/gen_typelibs.py          # write pkg/host/typelibs_generated.blood
    python3 tools/reference/gen_typelibs.py --check  # exit non-zero if generated file drifts
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
TYPELIB_DIR = REPO_ROOT / "tools" / "reference" / "typelibs"
OUTPUT_PATH = REPO_ROOT / "pkg" / "host" / "typelibs_generated.blood"

SOURCES = (
    ("word16.json", "WORD"),
    ("excel16.json", "EXCEL"),
    ("office16.json", "OFFICE"),
    ("vbide.json", "VBIDE"),
    ("msforms.json", "MSFORMS"),
    ("scripting.json", "SCRIPTING"),
    ("vbscript_regexp55.json", "REGEXP"),
    ("msxml2.json", "MSXML2"),
    ("adodb.json", "ADODB"),
    ("cdo.json", "CDO"),
    ("winhttp.json", "WINHTTP"),
    ("shell32.json", "SHELL32"),
    ("shdocvw.json", "SHDOCVW"),
    ("wshom.json", "WSHOM"),
    ("stdole.json", "STDOLE"),
    ("mshtml.json", "MSHTML"),
    ("dao.json", "DAO"),
    ("outlook16.json", "OUTLOOK"),
    ("powerpoint16.json", "POWERPOINT"),
    ("access16.json", "ACCESS"),
    ("adox.json", "ADOX"),
    ("speechlib.json", "SPEECHLIB"),
    ("wbemscripting.json", "WBEMSCRIPTING"),
    ("wia.json", "WIA"),
    ("wuapilib.json", "WUAPILIB"),
)

EXTRA_SOURCES: dict[str, tuple[str, ...]] = {
    "MSXML2": ("msxml3.json",),
}

EXTRA_GLOBALS: dict[str, tuple[tuple[str, str], ...]] = {
    "WORD": (("ThisDocument", "Document"),),
}

OPT_IN_GLOBALS = frozenset({"DAO", "OUTLOOK", "POWERPOINT", "ACCESS"})
OPT_IN_ENUMS = frozenset({"ACCESS"})

SHARED_ORDER = (
    "OFFICE",
    "VBIDE",
    "MSFORMS",
    "SCRIPTING",
    "REGEXP",
    "MSXML2",
    "ADODB",
    "CDO",
    "WINHTTP",
    "SHELL32",
    "SHDOCVW",
    "WSHOM",
    "STDOLE",
    "MSHTML",
    "DAO",
    "OUTLOOK",
    "POWERPOINT",
    "ACCESS",
    "ADOX",
    "SPEECHLIB",
    "WBEMSCRIPTING",
    "WIA",
    "WUAPILIB",
)

FORBIDDEN_DELIMS = set(",:;=\r\n\"\\$`")
FORBIDDEN_STR_VALUE_CHARS = set("\r\n\"\\$`")


def check_token(kind: str, text: str) -> None:
    bad = [ch for ch in text if ch in FORBIDDEN_DELIMS]
    if bad:
        raise ValueError(f"Unsupported character(s) {bad!r} in {kind}: {text!r}")


def check_str_const_value(name: str, text: str) -> None:
    bad = [ch for ch in text if ch in FORBIDDEN_STR_VALUE_CHARS]
    if bad:
        raise ValueError(f"Unsupported character(s) {bad!r} in string constant {name!r}: {text!r}")


def wrap_csv(items: list[str], max_width: int = 100) -> str:
    if not items:
        return ""
    lines: list[str] = []
    cur = items[0]
    for item in items[1:]:
        candidate = f"{cur},{item}"
        if len(candidate) > max_width:
            lines.append(cur)
            cur = item
        else:
            cur = candidate
    lines.append(cur)
    return "\n".join(lines)


def format_blood_raw_str(name: str, body: str) -> str:
    if not body:
        return f'priv const {name}: str = ""\n'
    return f'priv const {name}: str = "\n{body}\n"\n'


def generate_library_consts(
    json_path: Path,
    prefix: str,
    extra_paths: tuple[Path, ...] = (),
    extra_globals: tuple[tuple[str, str], ...] = (),
) -> tuple[str, str, int, int, int, int, int]:
    data = json.loads(json_path.read_text(encoding="utf-8"))
    lib_name = data["library"]
    check_token("library", lib_name)

    sources = [data]
    for ep in extra_paths:
        extra = json.loads(ep.read_text(encoding="utf-8"))
        if extra["library"] != lib_name:
            raise ValueError(f"Cannot merge {extra['library']!r} from {ep.name} into {lib_name!r}")
        sources.append(extra)

    types_by_lower: dict[str, str] = {}
    globals_by_lower: dict[str, tuple[str, str]] = {}
    enums_by_name: dict[str, dict[str, int]] = {}
    str_consts_by_lower: dict[str, tuple[str, str]] = {}

    for src in sources:
        for t in src["types"]:
            check_token("type", t)
            types_by_lower.setdefault(t.lower(), t)
        for g in src["globals"]:
            gname = g["name"]
            gtype = g.get("return_type", "")
            check_token("global name", gname)
            check_token("global return_type", gtype)
            key = gname.lower()
            if key in globals_by_lower and globals_by_lower[key][1] != gtype:
                raise ValueError(f"Conflicting global return type for {lib_name}.{gname}")
            globals_by_lower.setdefault(key, (gname, gtype))
        for enum_name, members in src["enums"].items():
            check_token("enum name", enum_name)
            dst_members = enums_by_name.setdefault(enum_name, {})
            for member_name, val in members.items():
                check_token("enum member", member_name)
                if not isinstance(val, int) or isinstance(val, bool) or val < -2147483648 or val > 2147483647:
                    raise ValueError(f"Enum value out of i32 range: {enum_name}.{member_name} = {val!r}")
                if member_name in dst_members and dst_members[member_name] != val:
                    raise ValueError(
                        f"Conflicting enum value for {lib_name}.{enum_name}.{member_name}: "
                        f"{dst_members[member_name]} vs {val}"
                    )
                dst_members.setdefault(member_name, val)
        for cname, cval in src.get("string_constants", {}).items():
            check_token("string constant name", cname)
            if not isinstance(cval, str):
                raise ValueError(f"String constant {lib_name}.{cname} is not a string: {cval!r}")
            check_str_const_value(f"{lib_name}.{cname}", cval)
            key = cname.lower()
            if key in str_consts_by_lower and str_consts_by_lower[key][1] != cval:
                raise ValueError(f"Conflicting string constant value for {lib_name}.{cname}")
            str_consts_by_lower.setdefault(key, (cname, cval))

    for gname, gtype in extra_globals:
        check_token("global name", gname)
        check_token("global return_type", gtype)
        key = gname.lower()
        if key in globals_by_lower and globals_by_lower[key][1] != gtype:
            raise ValueError(f"Conflicting extra global return type for {lib_name}.{gname}")
        globals_by_lower.setdefault(key, (gname, gtype))

    types = sorted(types_by_lower.values(), key=str.lower)
    globals_items = [
        f"{gname}:{gtype}"
        for gname, gtype in sorted(globals_by_lower.values(), key=lambda pair: pair[0].lower())
    ]

    enum_lines: list[str] = []
    const_count = 0
    for enum_name in sorted(enums_by_name.keys()):
        members = enums_by_name[enum_name]
        member_pairs = [
            f"{member_name}={members[member_name]}"
            for member_name in sorted(members.keys())
        ]
        const_count += len(member_pairs)
        if member_pairs:
            enum_lines.append(f"{enum_name}:{','.join(member_pairs)}")

    str_const_lines = [
        f"{cname}={cval}"
        for cname, cval in sorted(str_consts_by_lower.values(), key=lambda pair: pair[0].lower())
    ]

    types_text = wrap_csv(types)
    globals_text = wrap_csv(globals_items)
    enums_text = "\n".join(enum_lines)
    str_consts_text = "\n".join(str_const_lines)

    parts = [
        f'priv const {prefix}_TYPES: str = "{types_text}"\n' if "\n" not in types_text else format_blood_raw_str(f"{prefix}_TYPES", types_text),
        f'priv const {prefix}_GLOBALS: str = "{globals_text}"\n' if "\n" not in globals_text else format_blood_raw_str(f"{prefix}_GLOBALS", globals_text),
        f'priv const {prefix}_ENUMS: str = "{enums_text}"\n' if "\n" not in enums_text else format_blood_raw_str(f"{prefix}_ENUMS", enums_text),
    ]
    if str_const_lines:
        parts.append(
            f'priv const {prefix}_STR_CONSTANTS: str = "{str_consts_text}"\n'
            if "\n" not in str_consts_text
            else format_blood_raw_str(f"{prefix}_STR_CONSTANTS", str_consts_text)
        )
    consts_block = "\n".join(part.rstrip("\n") for part in parts)
    return consts_block, lib_name, len(types), len(globals_items), len(enum_lines), const_count, len(str_const_lines)


def _spec_expr(
    lib_name: str,
    prefix: str,
    include_globals: bool = True,
    include_enums: bool = True,
    has_str_consts: bool = False,
) -> str:
    globals_expr = f"{prefix}_GLOBALS" if include_globals else '""'
    enums_expr = f"{prefix}_ENUMS" if include_enums else '""'
    base = (
        f"engine.TypeLibrary.from_compact(engine.TypeLibSpec {{\n"
        f'    name: "{lib_name}",\n'
        f"    types: {prefix}_TYPES,\n"
        f"    globals: {globals_expr},\n"
        f"    enums: {enums_expr},\n"
        f"}})"
    )
    if has_str_consts:
        return f"{base}.with_str_constants({prefix}_STR_CONSTANTS)"
    return base


def _emit_fn(lines: list[str], doc: str, fn_name: str, specs: list[str]) -> None:
    lines.extend([
        f"/// {doc}",
        f"pub fn {fn_name}() -> Vec<engine.TypeLibrary> {{",
        "    [",
    ])
    for spec in specs:
        for sline in spec.splitlines():
            lines.append(f"        {sline}")
        lines[-1] += ","
    lines.extend([
        "    ]",
        "}",
        "",
    ])


def render() -> str:
    sections: list[str] = []
    lib_names: dict[str, str] = {}
    has_str_consts: dict[str, bool] = {}
    total_types = 0
    total_globals = 0
    total_enums = 0
    total_consts = 0
    total_str_consts = 0

    for filename, prefix in SOURCES:
        path = TYPELIB_DIR / filename
        extra_paths = tuple(TYPELIB_DIR / ef for ef in EXTRA_SOURCES.get(prefix, ()))
        extra_globals = EXTRA_GLOBALS.get(prefix, ())
        consts_block, lib_name, nt, ng, ne, nc, ns = generate_library_consts(
            path,
            prefix,
            extra_paths=extra_paths,
            extra_globals=extra_globals,
        )
        sections.append(consts_block)
        lib_names[prefix] = lib_name
        has_str_consts[prefix] = ns > 0
        total_types += nt
        total_globals += ng
        total_enums += ne
        total_consts += nc
        total_str_consts += ns

    word_specs = [_spec_expr(lib_names["WORD"], "WORD", include_globals=True, has_str_consts=has_str_consts["WORD"])]
    for prefix in SHARED_ORDER:
        word_specs.append(_spec_expr(
            lib_names[prefix],
            prefix,
            include_globals=(prefix not in OPT_IN_GLOBALS),
            include_enums=(prefix not in OPT_IN_ENUMS),
            has_str_consts=has_str_consts[prefix],
        ))
    word_specs.append(_spec_expr(lib_names["EXCEL"], "EXCEL", include_globals=False, has_str_consts=has_str_consts["EXCEL"]))

    excel_specs = [_spec_expr(lib_names["EXCEL"], "EXCEL", include_globals=True, has_str_consts=has_str_consts["EXCEL"])]
    for prefix in SHARED_ORDER:
        excel_specs.append(_spec_expr(
            lib_names[prefix],
            prefix,
            include_globals=(prefix not in OPT_IN_GLOBALS),
            include_enums=(prefix not in OPT_IN_ENUMS),
            has_str_consts=has_str_consts[prefix],
        ))
    excel_specs.append(_spec_expr(lib_names["WORD"], "WORD", include_globals=False, has_str_consts=has_str_consts["WORD"]))

    lines = [
        "/// Generated by tools/reference/gen_typelibs.py from tools/reference/typelibs/*.json.",
        "/// Do not edit by hand; rerun `python3 tools/reference/gen_typelibs.py` to update.",
        f"/// Totals: {total_types} types, {total_globals} globals, {total_enums} enums, {total_consts} constants, {total_str_consts} string constants.",
        "namespace host",
        "",
    ]
    _emit_fn(
        lines,
        "Returns the official Word, shared Office/COM, and secondary Excel (no globals) type libraries.",
        "word_type_libraries",
        word_specs,
    )
    _emit_fn(
        lines,
        "Returns the official Excel, shared Office/COM, and secondary Word (no globals) type libraries.",
        "excel_type_libraries",
        excel_specs,
    )
    lines.extend([
        "/// Upgrades secondary host/optional libraries (Excel, Word, DAO, Outlook, PowerPoint,",
        "/// Access) with their global roots (and opt-in enums for Access) when a VBA project",
        "/// explicitly lists them in its project references, preserving primary host order.",
        "pub fn merge_referenced_globals(libs: [engine.TypeLibrary], references: [str]) -> Vec<engine.TypeLibrary> {",
        "    let out: Vec<engine.TypeLibrary> = []",
        "    if libs.len == 0 {",
        "        return out",
        "    }",
        "    let want_excel = false",
        "    let want_word = false",
        "    let want_dao = false",
        "    let want_outlook = false",
        "    let want_powerpoint = false",
        "    let want_access = false",
        "    for ref_name in references {",
        '        if engine.ascii_eq_ignore_case(ref_name, "Excel") {',
        "            want_excel = true",
        '        } else if engine.ascii_eq_ignore_case(ref_name, "Word") {',
        "            want_word = true",
        '        } else if engine.ascii_eq_ignore_case(ref_name, "DAO") {',
        "            want_dao = true",
        '        } else if engine.ascii_eq_ignore_case(ref_name, "Outlook") {',
        "            want_outlook = true",
        '        } else if engine.ascii_eq_ignore_case(ref_name, "PowerPoint") {',
        "            want_powerpoint = true",
        '        } else if engine.ascii_eq_ignore_case(ref_name, "Access") {',
        "            want_access = true",
        "        }",
        "    }",
        "    for lib in libs {",
        '        if want_excel && lib.globals.is_empty() && engine.ascii_eq_ignore_case(lib.name, "Excel") {',
        "            out.push(engine.TypeLibrary.from_compact(engine.TypeLibSpec {",
        '                name: "Excel",',
        "                types: EXCEL_TYPES,",
        "                globals: EXCEL_GLOBALS,",
        "                enums: EXCEL_ENUMS,",
        "            }))",
        '        } else if want_word && lib.globals.is_empty() && engine.ascii_eq_ignore_case(lib.name, "Word") {',
        "            out.push(engine.TypeLibrary.from_compact(engine.TypeLibSpec {",
        '                name: "Word",',
        "                types: WORD_TYPES,",
        "                globals: WORD_GLOBALS,",
        "                enums: WORD_ENUMS,",
        "            }))",
        '        } else if want_dao && lib.globals.is_empty() && engine.ascii_eq_ignore_case(lib.name, "DAO") {',
        "            out.push(engine.TypeLibrary.from_compact(engine.TypeLibSpec {",
        '                name: "DAO",',
        "                types: DAO_TYPES,",
        "                globals: DAO_GLOBALS,",
        "                enums: DAO_ENUMS,",
        "            }))",
        '        } else if want_outlook && lib.globals.is_empty() && engine.ascii_eq_ignore_case(lib.name, "Outlook") {',
        "            out.push(engine.TypeLibrary.from_compact(engine.TypeLibSpec {",
        '                name: "Outlook",',
        "                types: OUTLOOK_TYPES,",
        "                globals: OUTLOOK_GLOBALS,",
        "                enums: OUTLOOK_ENUMS,",
        "            }))",
        '        } else if want_powerpoint && lib.globals.is_empty() && engine.ascii_eq_ignore_case(lib.name, "PowerPoint") {',
        "            out.push(engine.TypeLibrary.from_compact(engine.TypeLibSpec {",
        '                name: "PowerPoint",',
        "                types: POWERPOINT_TYPES,",
        "                globals: POWERPOINT_GLOBALS,",
        "                enums: POWERPOINT_ENUMS,",
        "            }))",
        '        } else if want_access && lib.globals.is_empty() && engine.ascii_eq_ignore_case(lib.name, "Access") {',
        "            out.push(engine.TypeLibrary.from_compact(engine.TypeLibSpec {",
        '                name: "Access",',
        "                types: ACCESS_TYPES,",
        "                globals: ACCESS_GLOBALS,",
        "                enums: ACCESS_ENUMS,",
        "            }))",
        "        } else {",
        "            out.push(lib.clone())",
        "        }",
        "    }",
        "    move out",
        "}",
        "",
    ])
    for section in sections:
        lines.append(section)
        lines.append("")
    return "\n".join(lines).rstrip("\n") + "\n"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--check", action="store_true", help="Verify generated output is up to date")
    args = parser.parse_args(argv)

    generated = render()
    if args.check:
        if not OUTPUT_PATH.is_file():
            print(f"error: {OUTPUT_PATH} does not exist; run without --check", file=sys.stderr)
            return 1
        existing = OUTPUT_PATH.read_text(encoding="utf-8")
        if existing != generated:
            print(f"error: {OUTPUT_PATH} is out of date; run python3 tools/reference/gen_typelibs.py", file=sys.stderr)
            return 1
        print(f"typelibs OK: {OUTPUT_PATH.relative_to(REPO_ROOT)} matches source JSONs")
        return 0

    OUTPUT_PATH.write_text(generated, encoding="utf-8")
    print(f"wrote {OUTPUT_PATH.relative_to(REPO_ROOT)} ({len(generated.encode('utf-8'))} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
