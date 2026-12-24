#!/usr/bin/env python3
"""Compare MockWordHost with what Microsoft Word did.

`tools/reference/capture_word.sh` recorded the scenarios of tests/host in Word. This runs the same
macros through the engine on `MockWordHost` and compares the text in UTF-16, the bold units, the
selection, the range that the macro left, and what the macro returned.

A difference that is understood is listed with its reason and the exact result of the mock in
tests/host/known-differences.json. It is printed and never counts as a match. A listed scenario
that starts to match, or changes, fails the check.

Exit status: 0 when every scenario matches or is a known difference, 1 otherwise, 2 on bad input.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import subprocess
import sys
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT / "tools" / "reference"))

import word_observation  # noqa: E402

HOST_DIR = REPO_ROOT / "tests" / "host"
OBSERVATION = HOST_DIR / "observations" / "word-win64-en-SG.json"
MODULES = ("WordMacro.bas", "WordScenarios.bas")
RUN_TIMEOUT_SECONDS = 20


def load_observation(path: Path) -> dict[str, Any]:
    """Read the observation and refuse one that belongs to other sources."""
    observation = json.loads(path.read_text(encoding="utf-8"))
    if observation.get("schema") != 1 or observation.get("kind") != "observation":
        raise ValueError(f"{path}: not a schema 1 observation")
    if observation["source"]["canonical_sha256"] != word_observation.source_digests():
        raise ValueError(f"{path}: the scenarios changed after the capture; run tools/reference/capture_word.sh")
    return observation


def run_mock(runner: Path, scenario: dict[str, Any]) -> dict[str, Any]:
    command = [
        str(runner),
        scenario["entry"],
        word_observation.to_hex(scenario["text"]),
        str(scenario["selection"]),
        scenario.get("mode", ""),
        *(str(HOST_DIR / name) for name in MODULES),
    ]
    done = subprocess.run(command, capture_output=True, timeout=RUN_TIMEOUT_SECONDS, check=False)
    if done.returncode != 0:
        raise ValueError(f"{scenario['id']}: {done.stderr.decode('utf-8', 'replace').strip()}")
    return word_observation.parse_report(done.stdout.decode("ascii").rstrip("\n"))


def differences(word: dict[str, Any], mock: dict[str, Any]) -> dict[str, Any]:
    """The facts that differ, as the mock has them. Only Word can save and open a document again."""
    names = [name for name in (*word, *mock) if name != "reopened"]
    return {name: mock.get(name) for name in dict.fromkeys(names) if word.get(name) != mock.get(name)}


def compare(word: dict[str, Any], mocks: dict[str, Any], known: dict[str, Any]) -> tuple[list[str], int, int]:
    """Return the lines to print, the number of matches, and the number of unexpected results."""
    lines: list[str] = []
    matched = unexpected = 0
    for name in known.keys() - word.keys():
        unexpected += 1
        lines.append(f"STALE    {name}: known difference for a scenario that does not exist")
    for name, facts in word.items():
        if name not in mocks:
            unexpected += 1
            lines.append(f"MISSING  {name}: the mock did not run it")
            continue
        differing = differences(facts, mocks[name])
        if not differing:
            matched += 1
            if name in known:
                unexpected += 1
                lines.append(f"FIXED    {name}: matches now; remove it from the known differences")
            continue
        # A fact that only Word has is None here, so the entry needs to list what the mock has.
        if name in known and known[name]["mock"] == {k: v for k, v in differing.items() if v is not None}:
            lines.append(f"KNOWN    {name}: {known[name]['reason']}")
            continue
        unexpected += 1
        for fact, value in differing.items():
            lines.append(f"DIFF     {name}: {fact}: Word {facts.get(fact)!r}, mock {value!r}")
    for name in mocks.keys() - word.keys():
        unexpected += 1
        lines.append(f"MISSING  {name}: not in the observation")
    return lines, matched, unexpected


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--runner", type=Path, default=REPO_ROOT / "target" / "word_runner")
    parser.add_argument("--observation", type=Path, default=OBSERVATION)
    args = parser.parse_args(argv)
    try:
        observation = load_observation(args.observation)
        known = json.loads((HOST_DIR / "known-differences.json").read_text(encoding="utf-8"))
        mocks = {scenario["id"]: run_mock(args.runner, scenario) for scenario in word_observation.load_scenarios()}
    except (OSError, ValueError, KeyError, subprocess.TimeoutExpired) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    lines, matched, unexpected = compare(observation["scenarios"], mocks, known)
    print("\n".join(lines))
    reopened = [
        name
        for name, facts in observation["scenarios"].items()
        if "reopened" in facts and facts["reopened"] != {k: facts["after"][k] for k in ("text", "bold")}
    ]
    if reopened:
        unexpected += len(reopened)
        print(f"DIFF     Word itself read another document back after it saved {reopened}")
    total = len(observation["scenarios"])
    print(
        f"{matched}/{total} scenarios match Microsoft Word {observation['reference']['office_file_version']}, "
        f"{sum(line.startswith('KNOWN') for line in lines)} known differences, {unexpected} unexpected"
    )
    return 1 if unexpected else 0


if __name__ == "__main__":
    raise SystemExit(main())
