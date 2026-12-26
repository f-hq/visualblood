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
    ("winhttp.json", "WINHTTP"),
)

SHARED_ORDER = (
    "OFFICE",
    "VBIDE",
    "MSFORMS",
    "SCRIPTING",
    "REGEXP",
    "MSXML2",
    "WINHTTP",
)

FORBIDDEN_DELIMS = set(",:;=\r\n\"\\$`")


def check_token(kind: str, text: str) -> None:
    bad = [ch for ch in text if ch in FORBIDDEN_DELIMS]
    if bad:
        raise ValueError(f"Unsupported character(s) {bad!r} in {kind}: {text!r}")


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


def generate_library_consts(json_path: Path, prefix: str) -> tuple[str, str, int, int, int, int]:
    data = json.loads(json_path.read_text(encoding="utf-8"))
    lib_name = data["library"]
    check_token("library", lib_name)

    types = list(data["types"])
    for t in types:
        check_token("type", t)

    globals_raw = list(data["globals"])
    globals_items: list[str] = []
    for g in globals_raw:
        gname = g["name"]
        gtype = g.get("return_type", "")
        check_token("global name", gname)
        check_token("global return_type", gtype)
        globals_items.append(f"{gname}:{gtype}")

    enums_dict = data["enums"]
    enum_lines: list[str] = []
    const_count = 0
    for enum_name in sorted(enums_dict.keys()):
        check_token("enum name", enum_name)
        members = enums_dict[enum_name]
        member_pairs: list[str] = []
        for member_name in sorted(members.keys()):
            val = members[member_name]
            check_token("enum member", member_name)
            if not isinstance(val, int) or isinstance(val, bool) or val < -2147483648 or val > 2147483647:
                raise ValueError(f"Enum value out of i32 range: {enum_name}.{member_name} = {val!r}")
            member_pairs.append(f"{member_name}={val}")
            const_count += 1
        if member_pairs:
            enum_lines.append(f"{enum_name}:{','.join(member_pairs)}")

    types_text = wrap_csv(types)
    globals_text = wrap_csv(globals_items)
    enums_text = "\n".join(enum_lines)

    parts = [
        f'priv const {prefix}_TYPES: str = "{types_text}"\n' if "\n" not in types_text else format_blood_raw_str(f"{prefix}_TYPES", types_text),
        f'priv const {prefix}_GLOBALS: str = "{globals_text}"\n' if "\n" not in globals_text else format_blood_raw_str(f"{prefix}_GLOBALS", globals_text),
        f'priv const {prefix}_ENUMS: str = "{enums_text}"\n' if "\n" not in enums_text else format_blood_raw_str(f"{prefix}_ENUMS", enums_text),
    ]
    consts_block = "\n".join(part.rstrip("\n") for part in parts)
    return consts_block, lib_name, len(types), len(globals_items), len(enum_lines), const_count


def _spec_expr(lib_name: str, prefix: str, include_globals: bool = True) -> str:
    globals_expr = f"{prefix}_GLOBALS" if include_globals else '""'
    return (
        f"engine.TypeLibrary.from_compact(engine.TypeLibSpec {{\n"
        f'    name: "{lib_name}",\n'
        f"    types: {prefix}_TYPES,\n"
        f"    globals: {globals_expr},\n"
        f"    enums: {prefix}_ENUMS,\n"
        f"}})"
    )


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
    total_types = 0
    total_globals = 0
    total_enums = 0
    total_consts = 0

    for filename, prefix in SOURCES:
        path = TYPELIB_DIR / filename
        consts_block, lib_name, nt, ng, ne, nc = generate_library_consts(path, prefix)
        sections.append(consts_block)
        lib_names[prefix] = lib_name
        total_types += nt
        total_globals += ng
        total_enums += ne
        total_consts += nc

    word_specs = [_spec_expr(lib_names["WORD"], "WORD", include_globals=True)]
    for prefix in SHARED_ORDER:
        word_specs.append(_spec_expr(lib_names[prefix], prefix, include_globals=True))
    word_specs.append(_spec_expr(lib_names["EXCEL"], "EXCEL", include_globals=False))

    excel_specs = [_spec_expr(lib_names["EXCEL"], "EXCEL", include_globals=True)]
    for prefix in SHARED_ORDER:
        excel_specs.append(_spec_expr(lib_names[prefix], prefix, include_globals=True))
    excel_specs.append(_spec_expr(lib_names["WORD"], "WORD", include_globals=False))

    lines = [
        "/// Generated by tools/reference/gen_typelibs.py from tools/reference/typelibs/*.json.",
        "/// Do not edit by hand; rerun `python3 tools/reference/gen_typelibs.py` to update.",
        f"/// Totals: {total_types} types, {total_globals} globals, {total_enums} enums, {total_consts} constants.",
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
