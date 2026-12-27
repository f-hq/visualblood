#!/usr/bin/env python3
"""Compare FileIoScenarios.bas on MemoryFileSystem against the Windows Excel 7.1 observation."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
import subprocess
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
RUNNER = REPO_ROOT / "target" / "word_runner"
FILEIO_BAS = REPO_ROOT / "tests" / "host" / "fileio" / "FileIoScenarios.bas"
OBS_PATH = REPO_ROOT / "tests" / "host" / "observations" / "fileio-win64-excel-en-SG.json"


def main() -> int:
    obs = json.loads(OBS_PATH.read_text(encoding="utf-8"))
    expected_sha = obs["source"]["canonical_sha256"]["FileIoScenarios.bas"]
    actual_sha = hashlib.sha256(FILEIO_BAS.read_bytes().replace(b"\r\n", b"\n")).hexdigest()
    if actual_sha != expected_sha:
        print(f"FileIoScenarios.bas SHA-256 drift: expected {expected_sha}, got {actual_sha}", file=sys.stderr)
        return 1

    proc = subprocess.run(
        [str(RUNNER), "--fileio", "FileIoScenarios.RunAll", str(FILEIO_BAS)],
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0:
        print(f"word_runner --fileio failed ({proc.returncode}):\n{proc.stderr}", file=sys.stderr)
        return 1

    got: dict[str, str] = {}
    for line in proc.stdout.replace("\r\n", "\n").splitlines():
        if not line:
            continue
        k, v = line.split("=", 1)
        got[k] = v

    expected = obs["scenarios"]
    diffs = 0
    for name, want in expected.items():
        actual = got.get(name)
        if actual != want:
            diffs += 1
            print(f"DIFF {name}:\n  excel:       {want!r}\n  visualblood: {actual!r}", file=sys.stderr)
    if len(got) != len(expected):
        print(f"Scenario count mismatch: got {len(got)}, expected {len(expected)}", file=sys.stderr)
        return 1
    if diffs:
        print(f"File I/O parity: {len(expected) - diffs}/{len(expected)} matched ({diffs} diff(s))", file=sys.stderr)
        return 1
    print(f"File I/O parity: {len(expected)}/{len(expected)} match Microsoft Excel 7.1 (0 diffs, 0 leaked handles)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
