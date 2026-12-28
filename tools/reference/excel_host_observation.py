#!/usr/bin/env python3
"""Parse Excel host scenario reports and record sanitized Microsoft Excel observations."""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import sys
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
EXCEL_HOST_DIR = REPO_ROOT / "tests" / "host" / "excel"
OBS_DIR = REPO_ROOT / "tests" / "host" / "observations"
SOURCES = ("ExcelScenarios.bas", "ExcelScenarios2.bas", "ExcelHarness.bas", "scenarios.json")


def load_scenarios() -> list[dict[str, Any]]:
    data = json.loads((EXCEL_HOST_DIR / "scenarios.json").read_text(encoding="utf-8"))
    scenarios = data["scenarios"]
    ids = [s["id"] for s in scenarios]
    if len(set(ids)) != len(ids):
        raise ValueError("duplicate scenario id in excel/scenarios.json")
    return scenarios


def from_hex(digits: str) -> str:
    if not digits:
        return ""
    return bytes.fromhex(digits).decode("utf-16-be", "surrogatepass")


def to_hex(text: str) -> str:
    return text.encode("utf-16-be", "surrogatepass").hex().upper()


def source_digests() -> dict[str, str]:
    return {
        name: hashlib.sha256((EXCEL_HOST_DIR / name).read_bytes().replace(b"\r\n", b"\n")).hexdigest()
        for name in SOURCES
    }


def parse_cells(encoded: str) -> dict[str, dict[str, Any]]:
    cells: dict[str, dict[str, Any]] = {}
    if not encoded:
        return cells
    for item in encoded.split(";"):
        if not item:
            continue
        loc, rest = item.split("=", 1)
        vt_s, val_hex, bold, form_hex = rest.split(":", 3)
        entry: dict[str, Any] = {
            "vartype": int(vt_s),
            "value": from_hex(val_hex),
            "bold": bold == "b",
        }
        formula = from_hex(form_hex)
        if formula:
            entry["formula"] = formula
        cells[loc] = entry
    return cells


def parse_single_report(text: str) -> dict[str, Any]:
    facts: dict[str, Any] = {}
    for line in text.splitlines():
        if not line:
            continue
        parts = line.split("|")
        tag = parts[0]
        if tag == "SCENARIO":
            continue
        if tag == "error":
            facts["error"] = {"number": int(parts[1]), "description": from_hex(parts[2])}
        elif tag == "answer":
            facts["answer"] = from_hex(parts[1])
        elif tag == "sheets":
            facts["sheets"] = [s for s in parts[1].split(",") if s] if len(parts) > 1 and parts[1] else []
        elif tag == "cells":
            facts["cells"] = parse_cells(parts[1] if len(parts) > 1 else "")
        elif tag == "stopped":
            facts["stopped"] = parts[1]
        else:
            raise ValueError(f"unknown fact tag {tag!r}")
    return facts


def parse_batch_report(raw: str, scenarios: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    entry_to_id = {s["entry"]: s["id"] for s in scenarios}
    blocks: dict[str, list[str]] = {}
    current: str | None = None
    for line in raw.replace("\r\n", "\n").splitlines():
        if line.startswith("SCENARIO|"):
            entry = line.split("|", 1)[1]
            if entry not in entry_to_id:
                raise ValueError(f"unexpected scenario entry {entry!r}")
            current = entry_to_id[entry]
            blocks[current] = []
        elif current is not None and line:
            blocks[current].append(line)
    return {sid: parse_single_report("\n".join(lines)) for sid, lines in blocks.items()}


def make_observation(captures: list[dict[str, Any]]) -> dict[str, Any]:
    first, second = captures
    if first["environment"] != second["environment"]:
        raise ValueError("the two Excel runs had different environments")
    if first["result"]["raw_value"] != second["result"]["raw_value"]:
        raise ValueError("the two Excel runs produced different scenario reports")
    scenarios = load_scenarios()
    parsed = parse_batch_report(first["result"]["raw_value"] or "", scenarios)
    wanted = [s["id"] for s in scenarios]
    if list(parsed.keys()) != wanted:
        raise ValueError(f"scenario mismatch: got {list(parsed.keys())}, expected {wanted}")
    env = first["environment"]
    arch = "win64" if env["process_arch"] == "x64" else "win32"
    return {
        "schema": 1,
        "kind": "observation",
        "case": "excel-host-scenarios",
        "profile": f"excel-{arch}-{env['locale']}",
        "source": {"canonical_sha256": source_digests()},
        "reference": env,
        "capture": {
            "method": "excel.com.application_run.preimported_workbook",
            "repeats_verified": 2,
            "repeat_ids": [c["repeat_id"] for c in captures],
            "captured_at_utc": [c["captured_at_utc"] for c in captures],
            "reviewed_origin": "tests/host/excel",
        },
        "scenarios": parsed,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd", required=True)
    rec = sub.add_parser("record")
    rec.add_argument("--dry-run", action="store_true")
    rec.add_argument("captures", nargs=2, type=Path)
    args = parser.parse_args(argv)
    if args.cmd == "record":
        caps = [json.loads(p.read_text(encoding="utf-8-sig")) for p in args.captures]
        obs = make_observation(caps)
        out_path = OBS_DIR / f"{obs['profile']}.json"
        if not args.dry_run:
            OBS_DIR.mkdir(parents=True, exist_ok=True)
            out_path.write_text(json.dumps(obs, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
            print(f"Wrote {out_path} ({len(obs['scenarios'])} scenarios, 2 byte-identical Excel runs)")
        else:
            print(f"Dry run OK: {len(obs['scenarios'])} scenarios")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
