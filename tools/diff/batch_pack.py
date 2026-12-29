#!/usr/bin/env python3
"""Batch `.xlsm` packer for the Visual Blood conformance corpus (stdlib Python 3 only).

Discovers all `tests/conformance/**/manifest.toml` cases, validates every manifest,
`.bas` module, and `prediction.json`, synthesizes `BatchRunner.bas`, renames module
names cleanly per case ID, and packs everything into one `.xlsm` workbook via
`tools/reference/pack_xlsm.py`.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
import json
from pathlib import Path
import re
import sys
import tempfile
import tomllib

REPO_ROOT = Path(__file__).resolve().parents[2]
REFERENCE_DIR = REPO_ROOT / "tools" / "reference"
DIFF_DIR = Path(__file__).resolve().parent
if str(REFERENCE_DIR) not in sys.path:
    sys.path.insert(0, str(REFERENCE_DIR))
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import compare  # noqa: E402
import pack_xlsm  # noqa: E402

GENERIC_MODULE_NAME = "case"
RESERVED_MODULE_NAMES = {"thisworkbook", "sheet1", "batchrunner"}
MAX_VBA_MODULE_NAME_LEN = 31
REQUIRED_MANIFEST_KEYS = (
    "id",
    "modules",
    "entry",
    "profiles",
    "stage",
    "capabilities",
    "instruction_limit",
)
VB_NAME_LINE_RE = re.compile(
    rb'^(?P<indent>\s*)Attribute\s+VB_Name\s*=\s*"(?P<name>[^"]+)"(?P<eol>\r?\n|$)',
    re.MULTILINE | re.IGNORECASE,
)


@dataclass(frozen=True)
class CaseEntry:
    case_id: str
    category: str
    slug: str
    case_dir: Path
    manifest: dict
    bas_paths: tuple[Path, ...]
    entry_module_orig: str
    entry_func: str
    prediction_path: Path
    prediction: dict
    module_names: dict[Path, str]
    entry_module_name: str


def _sanitize_ident(text: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", text).strip("_")
    if not cleaned:
        return "Mod"
    if not cleaned[0].isascii() or not cleaned[0].isalpha():
        cleaned = f"M_{cleaned}"
    return cleaned


def allocate_module_name(label: str, used_lower: set[str]) -> str:
    """Allocate a valid, unique VBA module name (<= 31 ASCII identifier chars)."""
    base = _sanitize_ident(label)
    candidate = base[:MAX_VBA_MODULE_NAME_LEN].rstrip("_")
    if candidate and candidate.lower() not in used_lower:
        used_lower.add(candidate.lower())
        return candidate

    suffix_idx = 2
    while True:
        suffix = f"_{suffix_idx}"
        prefix = base[: MAX_VBA_MODULE_NAME_LEN - len(suffix)].rstrip("_") or "M"
        candidate = f"{prefix}{suffix}"
        if candidate.lower() not in used_lower:
            used_lower.add(candidate.lower())
            return candidate
        suffix_idx += 1


def rewrite_vb_name(raw: bytes, new_name: str) -> bytes:
    """Replace the `Attribute VB_Name = "..."` directive with `new_name`."""
    if len(new_name) > MAX_VBA_MODULE_NAME_LEN or not re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", new_name):
        raise ValueError(f"Invalid VBA module name: {new_name!r}")

    def _repl(match: re.Match[bytes]) -> bytes:
        return (
            match.group("indent")
            + b'Attribute VB_Name = "'
            + new_name.encode("cp1252")
            + b'"'
            + match.group("eol")
        )

    updated, count = VB_NAME_LINE_RE.subn(_repl, raw, count=1)
    if count != 1:
        raise ValueError(f"Expected exactly one Attribute VB_Name directive when renaming to {new_name!r}")
    return updated


def _extract_vb_name(path: Path, raw: bytes) -> str:
    match = VB_NAME_LINE_RE.search(raw)
    if not match:
        raise ValueError(f"{path}: missing Attribute VB_Name directive")
    return match.group("name").decode("cp1252")


def _validate_manifest(manifest_path: Path, manifest: object) -> list[str]:
    errors: list[str] = []
    if not isinstance(manifest, dict):
        return [f"{manifest_path}: manifest must be a TOML table"]
    for key in REQUIRED_MANIFEST_KEYS:
        if key not in manifest:
            errors.append(f"{manifest_path}: missing required key {key!r}")
    if "id" in manifest and (not isinstance(manifest["id"], str) or not manifest["id"].strip()):
        errors.append(f"{manifest_path}: 'id' must be a non-empty string")
    if "modules" in manifest and (
        not isinstance(manifest["modules"], list)
        or not manifest["modules"]
        or not all(isinstance(m, str) and m.strip() for m in manifest["modules"])
    ):
        errors.append(f"{manifest_path}: 'modules' must be a non-empty list of strings")
    if "entry" in manifest:
        entry = manifest["entry"]
        if not isinstance(entry, str) or entry.count(".") != 1 or not all(p.strip() for p in entry.split(".")):
            errors.append(f"{manifest_path}: 'entry' must have form 'Module.Function'")
    if "profiles" in manifest and (
        not isinstance(manifest["profiles"], list)
        or not manifest["profiles"]
        or not all(isinstance(p, str) and p.strip() for p in manifest["profiles"])
    ):
        errors.append(f"{manifest_path}: 'profiles' must be a non-empty list of strings")
    if "instruction_limit" in manifest and (
        not isinstance(manifest["instruction_limit"], int)
        or isinstance(manifest["instruction_limit"], bool)
        or manifest["instruction_limit"] <= 0
    ):
        errors.append(f"{manifest_path}: 'instruction_limit' must be a positive integer")
    return errors


def discover_cases(conformance_dir: Path) -> list[CaseEntry]:
    """Discover and validate all conformance cases under `conformance_dir`."""
    if not conformance_dir.is_dir():
        raise ValueError(f"Conformance directory not found: {conformance_dir}")

    # The VBScript cases are no VBA modules. script_corpus.py reads them.
    manifest_paths = sorted(p for p in conformance_dir.rglob("manifest.toml") if p.relative_to(conformance_dir).parts[0] != "vbscript")
    if not manifest_paths:
        raise ValueError(f"No manifest.toml files found under {conformance_dir}")

    errors: list[str] = []
    raw_cases: list[tuple[str, Path, dict, tuple[Path, ...], str, str, Path, dict]] = []
    seen_ids_lower: dict[str, Path] = {}

    for manifest_path in manifest_paths:
        case_dir = manifest_path.parent
        try:
            manifest = tomllib.loads(manifest_path.read_text(encoding="utf-8"))
        except (OSError, tomllib.TOMLDecodeError) as exc:
            errors.append(f"{manifest_path}: failed to parse TOML: {exc}")
            continue

        m_errors = _validate_manifest(manifest_path, manifest)
        if m_errors:
            errors.extend(m_errors)
            continue

        case_id = manifest["id"]
        cid_lower = case_id.lower()
        if cid_lower in seen_ids_lower:
            errors.append(
                f"{manifest_path}: duplicate case id {case_id!r} (already defined in {seen_ids_lower[cid_lower]})"
            )
            continue
        seen_ids_lower[cid_lower] = manifest_path

        bas_paths: list[Path] = []
        mod_names_orig: set[str] = set()
        for mod_rel in manifest["modules"]:
            mod_path = case_dir / mod_rel
            if not mod_path.is_file():
                errors.append(f"{manifest_path}: missing module file {mod_rel!r}")
                continue
            try:
                orig_name = _extract_vb_name(mod_path, mod_path.read_bytes())
            except ValueError as exc:
                errors.append(str(exc))
                continue
            mod_names_orig.add(orig_name)
            bas_paths.append(mod_path)

        entry_mod, entry_func = manifest["entry"].split(".", 1)
        if bas_paths and entry_mod not in mod_names_orig:
            errors.append(f"{manifest_path}: entry module {entry_mod!r} not declared in modules {sorted(mod_names_orig)}")

        pred_path = case_dir / "prediction.json"
        if not pred_path.is_file():
            errors.append(f"{case_dir}: missing prediction.json")
            continue
        try:
            prediction = json.loads(pred_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            errors.append(f"{pred_path}: failed to parse JSON: {exc}")
            continue

        pred_errors = compare.validate_reference_record(prediction)
        if pred_errors:
            errors.extend(f"{pred_path}: {err}" for err in pred_errors)
            continue
        if prediction.get("schema") != 1:
            errors.append(f"{pred_path}: expected schema == 1, got {prediction.get('schema')!r}")
            continue
        if prediction.get("kind") != "prediction":
            errors.append(f"{pred_path}: expected kind == 'prediction', got {prediction.get('kind')!r}")
            continue
        if prediction.get("case") != case_id:
            errors.append(
                f"{pred_path}: case {prediction.get('case')!r} does not match manifest id {case_id!r}"
            )
            continue

        raw_cases.append((case_id, case_dir, manifest, tuple(bas_paths), entry_mod, entry_func, pred_path, prediction))

    if errors:
        raise ValueError("Conformance corpus validation failed:\n" + "\n".join(f"- {e}" for e in errors))

    raw_cases.sort(key=lambda item: item[0])
    used_names = set(RESERVED_MODULE_NAMES)
    entries: list[CaseEntry] = []

    for case_id, case_dir, manifest, bas_paths, entry_mod, entry_func, pred_path, prediction in raw_cases:
        rel = case_dir.relative_to(conformance_dir)
        category = rel.parts[0] if len(rel.parts) >= 2 else ""
        slug = rel.parts[-1]

        mod_map: dict[Path, str] = {}
        entry_mod_renamed = ""
        for bas_path in bas_paths:
            orig_name = _extract_vb_name(bas_path, bas_path.read_bytes())
            if orig_name.lower() == GENERIC_MODULE_NAME:
                new_name = allocate_module_name(f"C_{slug}", used_names)
            else:
                # Other modules of the case refer to this name, so it cannot change.
                new_name = orig_name
                if new_name.lower() in used_names:
                    raise ValueError(f"{bas_path}: module name {new_name!r} is already used by another case")
                used_names.add(new_name.lower())
            mod_map[bas_path] = new_name
            if orig_name == entry_mod:
                entry_mod_renamed = new_name

        entries.append(
            CaseEntry(
                case_id=case_id,
                category=category,
                slug=slug,
                case_dir=case_dir,
                manifest=manifest,
                bas_paths=bas_paths,
                entry_module_orig=entry_mod,
                entry_func=entry_func,
                prediction_path=pred_path,
                prediction=prediction,
                module_names=mod_map,
                entry_module_name=entry_mod_renamed,
            )
        )

    return entries


def generate_batch_runner(cases: list[CaseEntry]) -> bytes:
    """Synthesize `BatchRunner.bas` invoking every case's entry function in order.

    Splits calls into 100-case chunk helpers so `RunAll` stays well below VBE7's
    64 KB single-procedure compiled size limit as the corpus grows.
    """
    chunk_size = 100
    lines = [
        'Attribute VB_Name = "BatchRunner"',
        "Option Explicit",
        "",
    ]
    num_chunks = (len(cases) + chunk_size - 1) // chunk_size
    for cidx in range(num_chunks):
        chunk = cases[cidx * chunk_size : (cidx + 1) * chunk_size]
        lines.extend(
            [
                f"Private Function RunChunk_{cidx}() As String",
                "    Dim report As String",
                '    report = ""',
            ]
        )
        for entry in chunk:
            escaped_id = entry.case_id.replace('"', '""')
            lines.append(
                f'    report = report & "{escaped_id}|" & {entry.entry_module_name}.{entry.entry_func}() & vbCrLf'
            )
        lines.extend(
            [
                f"    RunChunk_{cidx} = report",
                "End Function",
                "",
            ]
        )
    lines.extend(
        [
            "Public Function RunAll() As String",
            "    Dim report As String",
            '    report = ""',
        ]
    )
    for cidx in range(num_chunks):
        lines.append(f"    report = report & RunChunk_{cidx}()")
    lines.extend(
        [
            "    RunAll = report",
            "End Function",
            "",
            "Public Sub PrintAll()",
            "    Debug.Print RunAll()",
            "End Sub",
            "",
        ]
    )
    return "\r\n".join(lines).encode("cp1252")


def pack_conformance_xlsm(
    conformance_dir: Path,
    output_path: Path,
    *,
    sys_kind: int = pack_xlsm.SYSKIND_WIN64,
) -> list[CaseEntry]:
    """Validate all conformance cases and pack them + `BatchRunner.bas` into one `.xlsm`."""
    cases = discover_cases(conformance_dir)
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        module_paths: list[Path] = []

        runner_path = tmp_dir / "BatchRunner.bas"
        runner_path.write_bytes(generate_batch_runner(cases))
        module_paths.append(runner_path)

        for entry in cases:
            for bas_path in entry.bas_paths:
                new_name = entry.module_names[bas_path]
                # Office stores source in the code page of the project, and the repository in UTF-8.
                source = bas_path.read_bytes().decode("utf-8").encode("cp1252")
                rewritten = rewrite_vb_name(source, new_name)
                out_bas = tmp_dir / f"{new_name}{bas_path.suffix.lower()}"
                out_bas.write_bytes(rewritten)
                module_paths.append(out_bas)

        pack_xlsm.pack_xlsm(module_paths, output_path, sys_kind=sys_kind)

    return cases


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Pack all tests/conformance cases and BatchRunner.bas into one .xlsm workbook."
    )
    parser.add_argument(
        "--conformance-dir",
        type=Path,
        default=REPO_ROOT / "tests" / "conformance",
        help="Root directory containing conformance case manifests.",
    )
    parser.add_argument("-o", "--output", required=True, type=Path, help="Output .xlsm path.")
    parser.add_argument(
        "--syskind",
        choices=("win32", "win64"),
        default="win64",
        help="PROJECTSYSKIND value (default: win64).",
    )
    args = parser.parse_args(argv)

    sys_kind = pack_xlsm.SYSKIND_WIN64 if args.syskind == "win64" else pack_xlsm.SYSKIND_WIN32
    cases = pack_conformance_xlsm(args.conformance_dir, args.output, sys_kind=sys_kind)
    print(f"Packed {len(cases)} conformance cases (+ BatchRunner) into {args.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
