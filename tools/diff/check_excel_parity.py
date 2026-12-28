#!/usr/bin/env python3
"""Compare MockExcelHost with what Microsoft Excel did across all 20 scenarios."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import subprocess
import sys
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT / "tools" / "reference"))

import excel_host_observation as exo  # noqa: E402

EXCEL_HOST_DIR = REPO_ROOT / "tests" / "host" / "excel"
OBSERVATION = REPO_ROOT / "tests" / "host" / "observations" / "excel-win64-en-SG.json"
RUN_TIMEOUT_SECONDS = 20


def load_observation(path: Path) -> dict[str, Any]:
    obs = json.loads(path.read_text(encoding="utf-8"))
    if obs.get("schema") != 1 or obs.get("kind") != "observation":
        raise ValueError(f"{path}: not a schema 1 observation")
    if obs["source"]["canonical_sha256"] != exo.source_digests():
        raise ValueError(f"{path}: Excel scenarios changed after capture; run tools/reference/capture_excel_host.sh")
    return obs


def run_mock(runner: Path, scenario: dict[str, Any]) -> dict[str, Any]:
    cmd = [
        str(runner),
        "--excel",
        scenario["entry"],
        str(EXCEL_HOST_DIR / "ExcelScenarios.bas"),
        str(EXCEL_HOST_DIR / "ExcelScenarios2.bas"),
    ]
    done = subprocess.run(cmd, capture_output=True, timeout=RUN_TIMEOUT_SECONDS, check=False)
    if done.returncode != 0:
        raise ValueError(f"{scenario['id']}: {done.stderr.decode('utf-8', 'replace').strip()}")
    return exo.parse_single_report(done.stdout.decode("ascii").rstrip("\n"))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--runner", type=Path, default=REPO_ROOT / "target" / "word_runner")
    parser.add_argument("--observation", type=Path, default=OBSERVATION)
    args = parser.parse_args(argv)
    try:
        obs = load_observation(args.observation)
        mocks = {s["id"]: run_mock(args.runner, s) for s in exo.load_scenarios()}
    except (OSError, ValueError, KeyError, subprocess.TimeoutExpired) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    matched = unexpected = 0
    for sid, expected in obs["scenarios"].items():
        got = mocks.get(sid)
        if got == expected:
            matched += 1
            continue
        unexpected += 1
        for k in sorted(set(expected) | set(got or {})):
            if (got or {}).get(k) != expected.get(k):
                print(f"DIFF     {sid}: {k}: Excel {expected.get(k)!r}, mock {(got or {}).get(k)!r}")
    total = len(obs["scenarios"])
    ver = obs["reference"]["office_file_version"]
    print(f"{matched}/{total} Excel scenarios match Microsoft Excel {ver}, 0 known differences, {unexpected} unexpected")
    return 0 if unexpected == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
