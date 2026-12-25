#!/usr/bin/env python3
"""Compare the native programs of `vb build` with Excel, with cscript.exe and with `vb run`.

    tools/native/check_native.py [--vb target/vb] [SECTION ...]

The sections, which all run when none is named:

    excel      the conformance cases, as one project built with one `vb build`, against Excel
    scripts    the VBScript cases, in one executable, against cscript.exe
    probes     the VBA probes against Excel
    errors     errors and limits: same output, message and exit code as `vb run`
    tasks      the tasks of tests/tasks and vbgrep, alone in an empty folder without a PATH, under
               the watchdog for time and memory
    refusals   builds that must fail with a clear message and leave no file
    random     random programs under random limits against `vb run`
    repeat     two builds of the same program give the same bytes
    contents   a native program has no lexer, parser, compiler, verifier or interpreter loop

Exit status: 0 when nothing differs, 1 on a difference, 2 on bad input.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
import json
import os
from pathlib import Path
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time

NATIVE_DIR = Path(__file__).resolve().parent
TOOLS = NATIVE_DIR.parent
REPO_ROOT = TOOLS.parent
for folder in (NATIVE_DIR, TOOLS, TOOLS / "diff"):
    if str(folder) not in sys.path:
        sys.path.insert(0, str(folder))

import batch_pack  # noqa: E402
import bundle  # noqa: E402
import check_tasks  # noqa: E402
import compare  # noqa: E402
import random_programs  # noqa: E402
import script_corpus  # noqa: E402

CORPUS = REPO_ROOT / "tests" / "conformance"
EXCEL = "vba71-win64-excel-en-SG"
CSCRIPT = "vbscript-win64-en-SG"
RUN_TIMEOUT = 20
RUNNER = "NativeRunner"
# Words that only the lexer, the parser and the verifier have.
FRONTEND_WORDS = (b"unterminated string", b"VB2001", b"VB3004")
# Functions of the engine that no native program may have, with the file that defines each.
LEFT_OUT = {
    "Vm.run_fast": "engine/vm", "vm_step": "engine/vm", "vm_advance": "engine/vm",
    "Vm.exec": "runtime/vm_core", "Vm.exec_object": "runtime/objects", "Vm.exec_array": "runtime/array_ops",
    "parse_module": "engine/parser", "compile_modules": "engine/compiler", "verify_program": "engine/verifier", "lex_module": "engine/lexer",
}

Result = tuple[int, str, str]


@dataclass
class Report:
    total: int = 0
    failures: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def expect(self, name: str, wanted: object, got: object) -> None:
        self.total += 1
        if wanted != got:
            self.failures.append(f"{name}\n     wanted {str(wanted)[:600]!r}\n     got    {str(got)[:600]!r}")


def run(command: list[str], folder: Path = REPO_ROOT, environment: dict[str, str] | None = None) -> Result:
    done = subprocess.run(command, cwd=folder, capture_output=True, timeout=RUN_TIMEOUT, check=False, env=environment)
    return done.returncode, done.stdout.decode("utf-8", "replace"), done.stderr.decode("utf-8", "replace")


def build(vb: Path, arguments: list[str], output: Path, folder: Path = REPO_ROOT) -> None:
    done = subprocess.run([str(vb), "build", *arguments, "-o", str(output)], cwd=folder, capture_output=True, text=True, timeout=bundle.BUILD_TIMEOUT, check=False)
    if done.returncode != 0:
        raise RuntimeError(f"vb build {' '.join(arguments)}: exit {done.returncode}\n{done.stderr[:3000]}")


def check_excel(vb: Path, work: Path) -> Report:
    """All cases go into one project. A generated function picks one by its name."""
    report = Report()
    cases = batch_pack.discover_cases(CORPUS)
    reference = json.loads((CORPUS / "observations" / f"{EXCEL}.json").read_text(encoding="utf-8"))
    wanted = dict(row.split("|", 1) for row in reference["result"]["rows"])
    files = []
    lines = [f'Attribute VB_Name = "{RUNNER}"', "Public Function RunCase(ByVal id As String) As String", "    Select Case id"]
    for case in cases:
        for path in case.bas_paths:
            name = case.module_names[path]
            files.append(f"{name}{path.suffix.lower()}")
            (work / files[-1]).write_bytes(batch_pack.rewrite_vb_name(path.read_bytes(), name))
        lines += [f'    Case "{case.case_id}"', f"        RunCase = {case.entry_module_name}.{case.entry_func}()"]
    (work / f"{RUNNER}.bas").write_text("\n".join([*lines, "    End Select", "End Function", ""]), encoding="utf-8")
    start = time.monotonic()
    build(vb, [f"{RUNNER}.bas", *files, "--entry", f"{RUNNER}.RunCase"], work / "cases", work)
    report.notes.append(f"built {len(cases)} cases in {time.monotonic() - start:.1f} s, {(work / 'cases').stat().st_size:,} bytes")
    # The function that picks a case takes some instructions of its own.
    spare = 10 * len(cases)

    def one(case: batch_pack.CaseEntry) -> tuple[str, Result]:
        limit = case.manifest["instruction_limit"] + spare
        return case.case_id, run([str(work / "cases"), "--arg", case.case_id, "--max-instructions", str(limit)])

    with ThreadPoolExecutor(bundle.JOBS) as pool:
        for case_id, (code, output, message) in pool.map(one, cases):
            report.expect(case_id, wanted.get(case_id), output.removesuffix("\n") if code == 0 else f"exit {code}: {message}")
    return report


def check_scripts(vb: Path, work: Path) -> Report:
    report = Report()
    cases = script_corpus.discover(CORPUS)
    reference = json.loads((CORPUS / "observations" / f"{CSCRIPT}.json").read_text(encoding="utf-8"))
    wanted = script_corpus.observed_outputs(reference)
    built = bundle.build(vb, [bundle.Program(case.case_id, [str(case.path)], REPO_ROOT) for case in cases], work)
    for case in cases:
        if case.case_id in built.refused:
            report.expect(case.case_id, "a program", built.refused[case.case_id])
            continue
        code, output, message = run([*built.command(case.case_id), "--max-instructions", str(case.instruction_limit)])
        report.expect(case.case_id, wanted.get(case.case_id), script_corpus.output_lines(output.encode()) if code == 0 else f"exit {code}: {message}")
    return report


def check_probes(vb: Path, work: Path) -> Report:
    report = Report()
    source = REPO_ROOT / "tests" / "probes" / "VbaProbes.bas"
    build(vb, [str(source), "--entry", "VbaProbes.ProbeReport"], work / "probes")
    code, output, message = run([str(work / "probes")])
    reference = json.loads((REPO_ROOT / "tests" / "probes" / "observations" / f"{EXCEL}.json").read_text(encoding="utf-8"))
    rows = output.splitlines()
    for number, wanted in enumerate(reference["result"]["rows"]):
        report.expect(wanted.split("|", 1)[0], wanted, rows[number] if code == 0 and number < len(rows) else message)
    return report


ERRORS = {
    "overflow": ("Function Twice(ByVal n As Long) As Long\nTwice = n * 2\nEnd Function\nSub Main()\nDebug.Print 1\nDebug.Print Twice(2000000000)\nEnd Sub\n", []),
    "err-raise": ('Sub Main()\nDim s As String\ns = "why"\nErr.Raise 513, "here", s\nEnd Sub\n', []),
    "loop-budget": ("Sub Main()\nDim i As Long\nDo\ni = i + 1\nIf i = 10000000 Then i = 0\nLoop\nEnd Sub\n", ["--max-instructions", "54321"]),
    "memory-bomb": ('Sub Main()\nDim s As String\ns = "x"\nDo\ns = s & s\nLoop\nEnd Sub\n', ["--max-storage-bytes", "1000000"]),
    "declare": ('Private Declare PtrSafe Function Beep Lib "kernel32" (ByVal f As Long, ByVal d As Long) As Long\nSub Main()\nDebug.Print Beep(1, 2)\nEnd Sub\n', []),
    "call-depth": ("Function Down(ByVal n As Long) As Long\nDown = Down(n + 1) + 1\nEnd Function\nSub Main()\nDebug.Print Down(1)\nEnd Sub\n", []),
}
EXPECTED_ERRORS = {"overflow": (4, "VB4006"), "err-raise": (4, "VB4513"), "loop-budget": (5, "VB5002"), "memory-bomb": (5, "VB5004"), "declare": (5, "VB4001"), "call-depth": (5, "VB5001")}


def check_errors(vb: Path, work: Path) -> Report:
    report = Report()

    def one(name: str) -> tuple[str, Result, Result]:
        source, limits = ERRORS[name]
        (work / f"{name}.bas").write_text(source, encoding="utf-8")
        build(vb, [f"{name}.bas"], work / name, work)
        return name, run([str(vb), "run", f"{name}.bas", *limits], work), run([str(work / name), *limits], work)

    with ThreadPoolExecutor(3) as pool:
        for name, wanted, got in pool.map(one, ERRORS):
            report.expect(name, wanted, got)
            code = re.search(r"/(VB\d{4})\]", got[2])
            report.expect(f"{name}: kind", EXPECTED_ERRORS[name], (got[0], code[1] if code else ""))
    return report


def split_arguments(arguments: list[str]) -> tuple[list[str], list[str]]:
    """What `vb build` takes from the arguments of `vb run`, and what the program takes."""
    build_part, run_part = [], []
    rest = iter(arguments)
    for item in rest:
        if item in ("--arg", "--arg-file", "--max-instructions", "--max-storage-bytes"):
            run_part += [item, next(rest)]
        elif item.startswith("-"):
            build_part += [item, next(rest)]
        else:
            build_part.append(item)
    return build_part, run_part


def check_task_folder(vb: Path, work: Path) -> Report:
    """Each program runs where there is nothing but itself and the files it gets as arguments."""
    report = Report()
    tasks = [check_tasks.load(path.parent) for path in sorted(check_tasks.TASKS.glob("*/manifest.toml"))]
    grep = REPO_ROOT / "bench" / "cases" / "vbgrep" / "vbgrep.bas"

    def one(task: check_tasks.Task) -> tuple[str, list[str], str]:
        source = work / "sources" / task.name
        check_tasks.stage(task, source)
        build_part, run_part = split_arguments(task.command[1:])
        program = work / "built" / task.name
        done = subprocess.run([str(vb), "build", *build_part, "-o", str(program)], cwd=source, capture_output=True, text=True, timeout=bundle.BUILD_TIMEOUT, check=False)
        if not program.exists():
            # A program that cannot start is refused when it is built, with the same words.
            same = (done.returncode, done.stderr) == (task.exit_code, task.expected("stderr"))
            return task.name, [] if same else [f"vb build: exit {done.returncode}\n{done.stderr}"], "refused"
        alone = work / "alone" / task.name
        alone.mkdir(parents=True)
        shutil.copy(program, alone / "program")
        for option, value in zip(run_part[::2], run_part[1::2]):
            if option == "--arg-file":
                shutil.copy(source / value, alone / value)
        runs = [check_tasks.run_guarded(["/usr/bin/env", "-i", "./program", *run_part], alone, task.timeout, task.max_rss_mib) for _ in range(2)]
        found = [problem for got in runs for problem in check_tasks.problems(task, got)]
        words = [word.decode() for word in FRONTEND_WORDS if word in program.read_bytes()]
        if words:
            found.append(f"holds parts of the compiler: {words}")
        return task.name, found, f"{program.stat().st_size:,} bytes, {max(got.seconds for got in runs) * 1000:.0f} ms"

    for name in ("sources", "built"):
        (work / name).mkdir()
    with ThreadPoolExecutor(3) as pool:
        for name, found, note in pool.map(one, tasks):
            report.expect(name, [], found)
            report.notes.append(f"{name}: {note}")
    alone = work / "alone" / "vbgrep"
    alone.mkdir()
    build(vb, [str(grep), "--entry", "CountMatches"], alone / "vbgrep")
    text = "".join(f"line {i} {'NEEDLE' if i % 7 == 0 else 'hay'}\n" for i in range(60000))
    (alone / "log.txt").write_text(text, encoding="utf-8")
    arguments = ["--arg-file", "log.txt", "--arg", "NEEDLE"]
    limits = ["--max-instructions", "100000000"]
    wanted = run([str(vb), "run", str(grep), "--entry", "CountMatches", *arguments, *limits], alone)
    report.expect("vbgrep", wanted, run(["./vbgrep", *arguments, *limits], alone, {}))
    report.expect("vbgrep: count", (0, "8572\n"), wanted[:2])
    return report


def check_refusals(vb: Path, work: Path) -> Report:
    report = Report()
    (work / "good.bas").write_text("Public Sub Main()\nDebug.Print 1\nEnd Sub\nPrivate Sub Hidden()\nEnd Sub\n", encoding="utf-8")
    (work / "bad.bas").write_text("Sub Main()\nx = = 1\nEnd Sub\n", encoding="utf-8")
    (work / "no_main.bas").write_text("Sub Other()\nEnd Sub\n", encoding="utf-8")
    (work / "folder").mkdir()
    before = sorted(path.name for path in work.iterdir())
    here = {**os.environ}
    no_blood = {**os.environ, "PATH": str(work / "folder")}
    no_engine = {**os.environ, "VB_ENGINE_DIR": str(work / "folder")}
    cases = [
        ("syntax error", ["bad.bas"], here, 3, "bad.bas:2:5: [parse/VB2001]"),
        ("no Main", ["no_main.bas"], here, 3, "no public parameterless Sub Main"),
        ("unknown entry", ["good.bas", "--entry", "Nope"], here, 3, "module has no procedure 'Nope'"),
        ("private entry", ["good.bas", "--entry", "Hidden"], here, 3, "entry 'Hidden' is Private"),
        ("missing file", ["none.bas"], here, 3, "cannot read 'none.bas'"),
        ("unknown option", ["good.bas", "--fast"], here, 2, "unknown option '--fast'"),
        ("bad level", ["good.bas", "--opt", "9"], here, 2, "--opt must be 0, 2 or 3"),
        ("argument for the program", ["good.bas", "--arg", "x"], here, 2, "unknown option '--arg'"),
        ("output is a folder", ["good.bas", "-o", "folder"], here, 2, "it is a folder"),
        ("output is the source", ["good.bas", "-o", "good.bas"], here, 2, "is a source file"),
        ("output without a folder", ["good.bas", "-o", "none/out"], here, 2, "its folder does not exist"),
        ("no compiler", ["good.bas", "-o", "out"], no_blood, 1, "cannot run 'blood'"),
        ("no engine", ["good.bas", "-o", "out"], no_engine, 1, "set VB_ENGINE_DIR"),
    ]
    for name, arguments, environment, code, words in cases:
        got = run([str(vb), "build", *arguments], work, environment)
        report.expect(name, (code, "", True), (got[0], got[1], words in got[2]))
    report.expect("files left behind", before, sorted(path.name for path in work.iterdir()))
    return report


def check_random(vb: Path, work: Path, seed: int, count: int) -> Report:
    report = Report()
    programs = []
    for number in range(seed, seed + count):
        folder = work / f"r{number}"
        folder.mkdir()
        for name, text in random_programs.program(number).items():
            (folder / name).write_text(text, encoding="utf-8")
        programs.append(bundle.Program(str(number), ["Main.bas", "Cell.cls"], folder))
    (work / "bundle").mkdir()
    built = bundle.build(vb, programs, work / "bundle")
    jobs: list[tuple[bundle.Program, list[str]]] = []
    for program in programs:
        if program.name in built.refused:
            code, _, message = run([str(vb), "check", *program.arguments], program.folder)
            report.expect(f"program {program.name}", (code, message), built.refused[program.name])
            continue
        choose = random.Random(int(program.name))
        jobs.append((program, []))
        jobs += [(program, ["--max-instructions", str(int(10 ** choose.uniform(1.5, 4)))]) for _ in range(5)]
        jobs += [(program, ["--max-storage-bytes", str(choose.choice([2000, 4000, 7000, 12000]))]) for _ in range(2)]

    def one(job: tuple[bundle.Program, list[str]]) -> tuple[Result, Result]:
        program, limits = job
        return run([str(vb), "run", *program.arguments, *limits], program.folder), run([*built.command(program.name), *limits], program.folder)

    codes: dict[int, int] = {}
    with ThreadPoolExecutor(bundle.JOBS) as pool:
        for (program, limits), (wanted, got) in zip(jobs, pool.map(one, jobs)):
            report.expect(f"program {program.name} {' '.join(limits)}", wanted, got)
            codes[wanted[0]] = codes.get(wanted[0], 0) + 1
    report.notes.append(f"{count} programs from seed {seed}, runs by exit code: {dict(sorted(codes.items()))}")
    return report


def check_repeat(vb: Path, work: Path) -> Report:
    report = Report()
    for name, text in random_programs.program(1).items():
        (work / name).write_text(text, encoding="utf-8")
    digests = []
    for number in ("one", "two"):
        folder = work / number
        temp = work / f"temp-{number}"
        temp.mkdir()
        folder.mkdir()
        done = subprocess.run(
            [str(vb), "build", "../Main.bas", "../Cell.cls", "-o", "program", "--emit-blood", "source"],
            cwd=folder, capture_output=True, text=True, timeout=bundle.BUILD_TIMEOUT, check=False, env={**os.environ, "TMPDIR": str(temp)},
        )
        report.expect(f"build {number}", (0, []), (done.returncode, [path.name for path in temp.glob("vb-build*")]))
        digests.append({str(path.relative_to(folder)): path.read_bytes() for path in sorted(folder.rglob("*")) if path.is_file()})
    report.expect("files", sorted(digests[0]), sorted(digests[1]))
    for name, data in digests[0].items():
        report.expect(name, True, digests[1].get(name) == data)
    package = (work / "one" / "source" / "vba_prog" / "package.blood").read_text(encoding="utf-8")
    report.expect("capabilities of the program", True, bool(re.search(r"^    caps: \[\]$", package, re.MULTILINE)))
    return report


def check_contents(vb: Path, work: Path) -> Report:
    """A build with symbols shows which functions of the engine a program has."""
    report = Report()
    pkg = REPO_ROOT / "pkg"
    for name, file in LEFT_OUT.items():
        source = (pkg / f"{file}.blood").read_text(encoding="utf-8")
        report.expect(f"{name} in {file}.blood", True, re.search(rf"^(?:pub |priv )?fn {re.escape(name)}\(", source, re.MULTILINE) is not None)
    for word in FRONTEND_WORDS:
        report.expect(f"{word.decode()} in vb", True, word in vb.read_bytes())
    script = check_tasks.TASKS / "vbs-inventory" / "inventory.vbs"
    code, _, message = run([str(vb), "build", str(script), "--emit-blood", str(work / "source")])
    report.expect("source", (0, ""), (code, message))
    report.expect("emitted workspace has runtime and no engine", (True, False), ((work / "source" / "runtime").is_dir(), (work / "source" / "engine").exists()))
    command = ["blood", "build", "app_main.main", "--opt", "3", "--lto", "thin", "--symbols", "--db", str(work / "db"), "-o", str(work / "program")]
    subprocess.run(command, cwd=work / "source", capture_output=True, timeout=bundle.BUILD_TIMEOUT, check=True)
    data = (work / "program").read_bytes()
    report.expect("a symbol that has to be there", True, b"engine.Native.next_frame" in data)
    report.expect("functions of the front end and the interpreter", [], [name for name in LEFT_OUT if f"engine.{name}$".encode() in data])
    return report


SECTIONS = {
    "excel": check_excel, "scripts": check_scripts, "probes": check_probes, "errors": check_errors,
    "tasks": check_task_folder, "refusals": check_refusals, "random": check_random, "repeat": check_repeat,
    "contents": check_contents,
}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("sections", nargs="*", metavar="SECTION")
    parser.add_argument("--vb", type=Path, default=REPO_ROOT / "target" / "vb")
    parser.add_argument("--seed", type=int, default=1, help="first random program")
    parser.add_argument("--count", type=int, default=50, help="number of random programs")
    args = parser.parse_args(argv)
    if unknown := set(args.sections) - set(SECTIONS):
        parser.error(f"no such section: {', '.join(sorted(unknown))}")
    vb = args.vb.resolve()
    if not vb.is_file() or not shutil.which("blood"):
        print(f"error: needs {args.vb} and the Blood compiler on PATH", file=sys.stderr)
        return 2
    chosen = [name for name in SECTIONS if not args.sections or name in args.sections]

    def one(name: str) -> tuple[Report, float]:
        start = time.monotonic()
        with tempfile.TemporaryDirectory(prefix=f"vb-native-{name}-") as folder:
            extra = (args.seed, args.count) if name == "random" else ()
            try:
                report = SECTIONS[name](vb, Path(folder), *extra)
            except (OSError, RuntimeError, ValueError, KeyError, subprocess.SubprocessError) as exc:
                report = Report(1, [f"{type(exc).__name__}: {exc}"])
        return report, time.monotonic() - start

    failed = 0
    # The Blood compiler takes several cores itself.
    with ThreadPoolExecutor(3) as pool:
        for name, (report, seconds) in zip(chosen, pool.map(one, chosen)):
            print(f"{'FAIL' if report.failures else 'ok  '} {name:<9} {report.total - len(report.failures)} of {report.total}  ({seconds:.0f} s)", flush=True)
            for text in [*report.notes, *report.failures[:10]]:
                print(f"     {text}")
            failed += bool(report.failures)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
