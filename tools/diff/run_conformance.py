#!/usr/bin/env python3
"""Run every conformance case in Visual Blood and compare it with Excel.

Each case runs as its own `vb run <module> --entry <entry>` process under the
instruction limit of its manifest. The result is compared, byte for byte, with the
recorded observation. The corpus digest must match the one Excel was captured
from, so an edited case cannot pass against an old observation.

A difference that is understood but not fixed yet is listed, with its reason and
the exact wrong result, in `tests/conformance/known-differences.json`. The list
hides nothing: a listed case is still printed and never counts as a match. A
listed case that starts to match, or changes to another result, fails the run.

Exit status: 0 when every case matches or is a known difference, 1 on any other
difference, 2 on bad input.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import sys

DIFF_DIR = Path(__file__).resolve().parent
REPO_ROOT = DIFF_DIR.parents[1]
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import batch_pack  # noqa: E402
import compare  # noqa: E402

DEFAULT_PROFILE = "vba71-win64-excel-en-SG"
CASE_TIMEOUT_SECONDS = 20


def corpus_digest(corpus: Path) -> str:
    """Digest of every manifest and module, computed as `capture_conformance.sh` does."""
    digest = hashlib.sha256()
    for path in sorted(corpus.rglob("*")):
        if path.is_file() and (path.name == "manifest.toml" or path.suffix.lower() == ".bas"):
            rel = path.relative_to(corpus).as_posix()
            digest.update(f"{rel}\0{compare.canonical_sha256_file(path)}\n".encode("utf-8"))
    return digest.hexdigest()


def load_known(path: Path) -> dict[str, dict[str, str]]:
    """Read the known differences: case id to `vb` (its result) and `reason`."""
    known = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(known, dict):
        raise ValueError(f"{path}: expected an object")
    for case_id, entry in known.items():
        if not isinstance(entry, dict) or set(entry) != {"vb", "reason"} or not all(entry.values()):
            raise ValueError(f"{path}: {case_id} needs non-empty 'vb' and 'reason'")
    return known


def run_case(vb: Path, case: batch_pack.CaseEntry) -> tuple[str, str]:
    """Return the result of one case and, after a failure, its error text.

    The result is `VarType|value`, or `exit N CODE` when the run failed.
    """
    if len(case.bas_paths) != 1:
        return "not run", "case has several modules, which vb cannot load yet"
    command = [
        str(vb),
        "run",
        str(case.bas_paths[0]),
        "--entry",
        f"{case.entry_module_orig}.{case.entry_func}",
        "--max-instructions",
        str(case.manifest["instruction_limit"]),
    ]
    try:
        done = subprocess.run(command, capture_output=True, timeout=CASE_TIMEOUT_SECONDS, check=False)
    except subprocess.TimeoutExpired:
        return "timeout", f"timed out after {CASE_TIMEOUT_SECONDS} s"
    if done.returncode != 0:
        message = done.stderr.decode("utf-8", "replace").strip()
        code = re.search(r"/(VB\d{4})\]", message)
        return f"exit {done.returncode} {code[1] if code else 'no code'}", message
    text = done.stdout.decode("utf-8")
    # The CLI adds one newline to a returned value that does not end with one.
    return text.removesuffix("\n"), ""


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--vb", type=Path, default=REPO_ROOT / "target" / "vb")
    parser.add_argument("--corpus", type=Path, default=REPO_ROOT / "tests" / "conformance")
    parser.add_argument("--reference", type=Path)
    parser.add_argument("--profile", default=DEFAULT_PROFILE)
    parser.add_argument("--known", type=Path, help="known differences (default: in the corpus)")
    args = parser.parse_args(argv)
    corpus = args.corpus.resolve()
    reference_path = args.reference or corpus / "observations" / f"{args.profile}.json"

    try:
        cases = batch_pack.discover_cases(corpus)
        reference = json.loads(reference_path.read_text(encoding="utf-8"))
        known = load_known(args.known or corpus / "known-differences.json")
    except (OSError, ValueError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    problems = compare.validate_reference_record(reference)
    if not problems and reference["profile"] != args.profile:
        problems = [f"reference profile is {reference['profile']!r}, expected {args.profile!r}"]
    if not problems:
        actual = corpus_digest(corpus)
        recorded = reference.get("source", {}).get("canonical_sha256")
        if actual != recorded:
            problems = [f"stale observation: corpus digest {actual} != recorded {recorded}"]
    if not args.vb.is_file():
        problems.append(f"missing {args.vb}; run 'make check' first")
    if problems:
        for problem in problems:
            print(f"error: {problem}", file=sys.stderr)
        return 2

    expected = {row.split("|", 1)[0]: row.split("|", 1)[1] for row in reference["result"]["rows"]}
    with ThreadPoolExecutor(max_workers=min(8, os.cpu_count() or 1)) as pool:
        results = list(pool.map(lambda case: run_case(args.vb, case), cases))

    matched = known_count = 0
    unexpected: list[str] = []
    for case, (actual, error) in zip(cases, results):
        wanted = expected.pop(case.case_id, None)
        if wanted is None:
            unexpected.append(case.case_id)
            print(f"MISSING  {case.case_id}: no Excel observation")
        elif not error and actual == wanted:
            matched += 1
            if case.case_id in known:
                unexpected.append(case.case_id)
                print(f"FIXED    {case.case_id}: matches now; remove it from the known differences")
        elif case.case_id in known and known[case.case_id]["vb"] == actual:
            known_count += 1
            print(f"KNOWN    {case.case_id}: expected {wanted!r}, got {actual!r}")
            print(f"         {known[case.case_id]['reason']}")
        else:
            unexpected.append(case.case_id)
            print(f"{'ERROR' if error else 'DIFF':8} {case.case_id}: expected {wanted!r}, got {actual!r} {error}".rstrip())
    for case_id in known.keys() - {case.case_id for case in cases}:
        unexpected.append(case_id)
        print(f"STALE    {case_id}: known difference for a case that does not exist")
    for case_id in expected:
        unexpected.append(case_id)
        print(f"MISSING  {case_id}: observed in Excel but not in the corpus")
    total = len(cases) + len(expected)
    print(f"{matched}/{total} cases match {reference['profile']} (Excel build {reference['reference'].get('excel_build', 'unknown')}), {known_count} known differences, {len(unexpected)} unexpected")
    return 1 if unexpected else 0


if __name__ == "__main__":
    raise SystemExit(main())
