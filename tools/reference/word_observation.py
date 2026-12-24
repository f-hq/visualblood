#!/usr/bin/env python3
"""Prepare the Word scenarios and turn two raw captures into one observation.

`capture_word.sh` calls `config` before a run and `record` after two of them. The report of a
scenario has one line for each fact; `parse_report` describes them.
"""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import sys
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
HOST_DIR = REPO_ROOT / "tests" / "host"
SOURCES = ("WordMacro.bas", "WordScenarios.bas", "WordHarness.bas", "scenarios.json")


def load_scenarios() -> list[dict[str, Any]]:
    scenarios = json.loads((HOST_DIR / "scenarios.json").read_text(encoding="utf-8"))["scenarios"]
    ids = [scenario["id"] for scenario in scenarios]
    if len(set(ids)) != len(ids):
        raise ValueError("two scenarios have the same id")
    return scenarios


def to_hex(text: str) -> str:
    """UTF-16 units, four digits each."""
    return text.encode("utf-16-be", "surrogatepass").hex().upper()


def from_hex(digits: str) -> str:
    return bytes.fromhex(digits).decode("utf-16-be", "surrogatepass")


def source_digests() -> dict[str, str]:
    """Digest of each reviewed source, with LF line ends as Git stores them."""
    return {
        name: hashlib.sha256((HOST_DIR / name).read_bytes().replace(b"\r\n", b"\n")).hexdigest() for name in SOURCES
    }


def parse_report(report: str) -> dict[str, Any]:
    """Read the lines of one scenario.

    before, after   units | bold mask | selection start | selection end
    reopened        units | bold mask, after the document was saved and opened again
    range           start | end of the range that the scenario left
    answer          text that the scenario returned
    error           number | description of an error that nothing handled
    closed          the document is gone
    stopped         code of a stop that the program cannot handle. Only Visual Blood has this
    """
    facts: dict[str, Any] = {}
    for line in report.split("\n"):
        name, *fields = line.split("|")
        if name in facts:
            raise ValueError(f"{name} was reported twice")
        if name in ("before", "after"):
            text, bold, start, end = fields
            facts[name] = {"text": from_hex(text), "bold": bold, "selection": [int(start), int(end)]}
        elif name == "reopened":
            text, bold = fields
            facts[name] = {"text": from_hex(text), "bold": bold}
        elif name == "range":
            facts[name] = [int(field) for field in fields]
        elif name == "answer":
            facts[name] = from_hex(fields[0])
        elif name == "error":
            facts[name] = {"number": int(fields[0]), "description": from_hex(fields[1])}
        elif name == "closed":
            facts[name] = True
        elif name == "stopped":
            facts[name] = fields[0]
        else:
            raise ValueError(f"unknown fact {name!r}")
    return facts


def write_config(repeat: str, claim: str) -> dict[str, Any]:
    return {
        "repeat_id": repeat,
        "claim_name": claim,
        "scenarios": [
            {
                "id": scenario["id"],
                "entry": scenario["entry"],
                "text_utf16_hex": to_hex(scenario["text"]),
                "selection": scenario["selection"],
                "mode": scenario.get("mode", ""),
            }
            for scenario in load_scenarios()
        ],
    }


def make_observation(captures: list[dict[str, Any]]) -> dict[str, Any]:
    first, second = captures
    if first["environment"] != second["environment"]:
        raise ValueError("the two runs had different environments")
    if first["reports"] != second["reports"]:
        differing = [name for name in first["reports"] if first["reports"][name] != second["reports"].get(name)]
        raise ValueError(f"the two runs differ in {differing}")
    wanted = [scenario["id"] for scenario in load_scenarios()]
    if list(first["reports"]) != wanted:
        raise ValueError("the runs do not have the scenarios of scenarios.json")
    environment = first["environment"]
    arch = "win64" if environment["process_arch"] == "x64" else "win32"
    return {
        "schema": 1,
        "kind": "observation",
        "case": "word-host-scenarios",
        "profile": f"word-{arch}-{environment['locale']}",
        "source": {"canonical_sha256": source_digests()},
        "reference": environment,
        "capture": {
            "method": "word.com.application_run.staged_docm",
            "repeats_verified": 2,
            "repeat_ids": [capture["repeat_id"] for capture in captures],
            "captured_at_utc": [capture["captured_at_utc"] for capture in captures],
            "reviewed_origin": "tests/host",
        },
        "scenarios": {name: parse_report(first["reports"][name]) for name in wanted},
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    commands = parser.add_subparsers(dest="command", required=True)
    config = commands.add_parser("config")
    config.add_argument("--repeat", required=True)
    config.add_argument("--claim", default="")
    record = commands.add_parser("record")
    record.add_argument("--dry-run", action="store_true")
    record.add_argument("captures", nargs=2, type=Path)
    args = parser.parse_args(argv)

    if args.command == "config":
        print(json.dumps(write_config(args.repeat, args.claim), indent=2))
        return 0
    try:
        observation = make_observation([json.loads(path.read_text(encoding="utf-8-sig")) for path in args.captures])
    except ValueError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    text = json.dumps(observation, indent=2) + "\n"
    if args.dry_run:
        print(text)
        return 0
    path = HOST_DIR / "observations" / f"{observation['profile']}.json"
    path.parent.mkdir(exist_ok=True)
    path.write_text(text, encoding="utf-8")
    print(f"Two runs agree on {len(observation['scenarios'])} scenarios. Wrote {path.relative_to(REPO_ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
