#!/usr/bin/env python3
"""Run the same programs through every build of Visual Blood and compare the results.

The builds are the `vb` program, the C library, the Rust crate and the WebAssembly
module. The programs are the 12 probes, every conformance case, and a few programs
that must fail. For each program the exit status, the output and the diagnostics
must be the same bytes everywhere. The probes and the cases must also give what
Excel returned, so a mistake that all builds share is found too.

`tools/check-parity.sh` builds everything and calls this. Exit status: 0 when all
results agree, 1 on a mismatch, 2 when something could not run.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile

DIFF_DIR = Path(__file__).resolve().parent
REPO_ROOT = DIFF_DIR.parents[1]
if str(DIFF_DIR) not in sys.path:
    sys.path.insert(0, str(DIFF_DIR))

import batch_pack  # noqa: E402
import compare  # noqa: E402
import run_conformance  # noqa: E402

PROFILE = run_conformance.DEFAULT_PROFILE
RUN_TIMEOUT_SECONDS = 60

# Name, source and the exit status that `vb` documents for it.
FAILURES = (
    ("failure.syntax", "Public Function F()\nF = = 1\nEnd Function\n", 3),
    ("failure.no-entry", "Private Function F()\nEnd Function\n", 3),
    ("failure.overflow", 'Public Function F()\nDebug.Print "lost"\nF = 2147483647 + 1\nEnd Function\n', 4),
    ("failure.raise", 'Public Function F()\nErr.Raise 1234, "me", "Größe 血"\nEnd Function\n', 4),
    ("failure.limit", "Public Function F()\nDo\nLoop\nEnd Function\n", 5),
    ("failure.unsupported", "Public Function F()\nOpen \"a\" For Input As #1\nEnd Function\n", 6),
)


@dataclass(frozen=True)
class Result:
    """What a program did: `vb run` would exit with `status` and write these bytes."""

    status: int
    stdout: bytes
    stderr: bytes

    def __str__(self) -> str:
        return f"exit {self.status}, output {self.stdout!r}, diagnostics {self.stderr!r}"


@dataclass(frozen=True)
class Program:
    name: str
    entry: str
    limit: int
    modules: tuple[str, ...]
    wanted: bytes | None = None  # The value that Excel returned.
    wanted_status: int = 0

    def plan_line(self) -> str:
        fields = [self.name, self.entry, str(self.limit)]
        for path in self.modules:
            fields += ["class" if path.lower().endswith(".cls") else "standard", path]
        if any("\t" in field or "\n" in field for field in fields):
            raise ValueError(f"{self.name}: a tab or a line end cannot be in a plan")
        return "\t".join(fields) + "\n"


def with_line_end(value: bytes) -> bytes:
    """`vb run` ends the value with a line end unless it has one."""
    return value if value.endswith(b"\n") else value + b"\n"


def recorded_rows(path: Path, source_digest: str) -> list[str]:
    """The rows of an Excel observation, if it belongs to the source as it is now."""
    record = json.loads(path.read_text(encoding="utf-8"))
    problems = compare.validate_reference_record(record)
    if problems:
        raise ValueError(f"{path}: {problems[0]}")
    if record["source"]["canonical_sha256"] != source_digest:
        raise ValueError(f"{path}: the observation belongs to another version of the source")
    return record["result"]["rows"]


def collect_programs(scratch: Path) -> list[Program]:
    """All programs. Paths are relative to the repository, or in `scratch`."""
    probes = REPO_ROOT / "tests" / "probes" / "VbaProbes.bas"
    corpus = REPO_ROOT / "tests" / "conformance"
    rows = recorded_rows(probes.parent / "observations" / f"{PROFILE}.json", compare.canonical_sha256_file(probes))
    programs = [
        Program(
            "probes",
            "VbaProbes.ProbeReport",
            1_000_000,
            (probes.relative_to(REPO_ROOT).as_posix(),),
            "".join(f"{row}\r\n" for row in rows).encode("utf-8"),
        )
    ]
    recorded = recorded_rows(corpus / "observations" / f"{PROFILE}.json", run_conformance.corpus_digest(corpus))
    values = dict(row.split("|", 1) for row in recorded)
    for case in batch_pack.discover_cases(corpus):
        programs.append(
            Program(
                case.case_id,
                f"{case.entry_module_orig}.{case.entry_func}",
                case.manifest["instruction_limit"],
                tuple(Path(path).resolve().relative_to(REPO_ROOT).as_posix() for path in case.bas_paths),
                values.pop(case.case_id).encode("utf-8"),
            )
        )
    if values:
        raise ValueError(f"no case for the recorded results {sorted(values)}")
    for name, source, status in FAILURES:
        path = scratch / f"{name}.bas"
        path.write_text(source, encoding="utf-8")
        programs.append(Program(name, "F", 20_000, (str(path),), None, status))
    return programs


def run_cli(vb: Path, program: Program) -> Result:
    command = [str(vb), "run", *program.modules, "--entry", program.entry, "--max-instructions", str(program.limit)]
    done = subprocess.run(command, cwd=REPO_ROOT, capture_output=True, timeout=RUN_TIMEOUT_SECONDS, check=False)
    return Result(done.returncode, done.stdout, done.stderr)


def parse_report(text: str) -> dict[str, Result]:
    """Read what a runner printed: name, status, output and diagnostics, the last two in hex."""
    results: dict[str, Result] = {}
    for line in text.splitlines():
        name, status, stdout, stderr = line.split("\t")
        if name in results:
            raise ValueError(f"{name} was reported twice")
        results[name] = Result(int(status), bytes.fromhex(stdout), bytes.fromhex(stderr))
    return results


def run_plan(command: list[str], plan: Path) -> dict[str, Result]:
    done = subprocess.run([*command, str(plan)], cwd=REPO_ROOT, capture_output=True, timeout=RUN_TIMEOUT_SECONDS, check=False)
    if done.returncode != 0:
        raise ValueError(f"{command[0]} exited with {done.returncode}: {done.stderr.decode('utf-8', 'replace').strip()}")
    return parse_report(done.stdout.decode("utf-8"))


def find_mismatches(programs: list[Program], results: dict[str, dict[str, Result]]) -> list[str]:
    """One line for each result that differs from Excel, or from the first target."""
    problems: list[str] = []
    names = {program.name for program in programs}
    first = next(iter(results))
    for target, by_name in results.items():
        problems += [f"{target}: {name} was not in the plan" for name in sorted(by_name.keys() - names)]
        for program in programs:
            actual = by_name.get(program.name)
            if actual is None:
                problems.append(f"{target}: {program.name} has no result")
                continue
            if program.wanted is not None:
                wanted = Result(0, with_line_end(program.wanted), b"")
                if actual != wanted:
                    problems.append(f"{target}: {program.name}: {actual}\n    Excel: {wanted}")
            elif actual.status != program.wanted_status or actual.stdout or not actual.stderr:
                problems.append(f"{target}: {program.name}: {actual}\n    expected exit {program.wanted_status} with diagnostics only")
            reference = results[first].get(program.name)
            if reference is not None and actual != reference:
                problems.append(f"{target}: {program.name}: {actual}\n    {first}: {reference}")
    return problems


def main(argv: list[str] | None = None) -> int:
    target = REPO_ROOT / "target"
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--vb", type=Path, default=target / "vb")
    parser.add_argument("--c-runner", type=Path, default=target / "cabi" / "parity_runner")
    parser.add_argument("--rust-runner", type=Path, default=REPO_ROOT / "bindings/rust/target/debug/examples/parity")
    parser.add_argument("--wasm", type=Path, default=target / "visualblood.wasm")
    args = parser.parse_args(argv)

    try:
        with tempfile.TemporaryDirectory(prefix="vb-parity-") as folder:
            scratch = Path(folder)
            programs = collect_programs(scratch)
            plan = scratch / "plan.tsv"
            plan.write_text("".join(program.plan_line() for program in programs), encoding="utf-8")
            with ThreadPoolExecutor(max_workers=min(8, os.cpu_count() or 1)) as pool:
                cli = list(pool.map(lambda program: run_cli(args.vb.resolve(), program), programs))
            results = {
                "Native CLI": {program.name: result for program, result in zip(programs, cli)},
                "C library": run_plan([str(args.c_runner.resolve())], plan),
                "Rust crate": run_plan([str(args.rust_runner.resolve())], plan),
                "WebAssembly": run_plan(["node", "bindings/wasm/parity_runner.mjs", str(args.wasm.resolve())], plan),
            }
    except (OSError, ValueError, KeyError, subprocess.TimeoutExpired) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2

    problems = find_mismatches(programs, results)
    for problem in problems:
        print(f"MISMATCH {problem}")
    cases = [p for p in programs if p.wanted is not None and p.name != "probes"]
    for name, by_name in results.items():
        matched = sum(by_name.get(p.name) == Result(0, with_line_end(p.wanted), b"") for p in cases)
        probes = by_name["probes"].stdout.count(b"\n") if "probes" in by_name else 0
        same = sum(by_name.get(p.name) == results["Native CLI"][p.name] for p in programs)
        print(f"{name:12} {matched}/{len(cases)} cases equal Excel, {probes} probe rows, {same}/{len(programs)} results equal the native CLI")
    runs = len(programs) * len(results)
    print(f"{len(cases)} cases, the probes and {len(FAILURES)} failing programs on {len(results)} builds: {runs} runs, {len(problems)} mismatches")
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
