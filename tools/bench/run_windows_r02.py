#!/usr/bin/env python3
"""Time vb.exe against Microsoft Excel VBA 7.1 on one Windows machine, in pairs.

    VB_REF_HOST=<ssh-alias> tools/bench/run_windows_r02.py run
    tools/bench/run_windows_r02.py report tests/captures/windows-r02-A.json tests/captures/windows-r02-B.json

`run` builds vb.exe on the host from the committed sources, runs one session of windows_r02.ps1
and stores the raw capture in the ignored tests/captures/. `report` checks two sessions and prints
the tables for docs/PERFORMANCE.md. A sample with a wrong checksum makes the whole session invalid.

The time of Excel is one batch inside VBA. The time of vb.exe is its whole process: it starts,
reads the files, compiles them, runs the batch and exits. A ratio is Excel divided by vb.exe, so a
ratio above 1 favors vb.exe.
"""

from __future__ import annotations

import argparse
from datetime import datetime, timezone
import gzip
import hashlib
import json
import os
from pathlib import Path
import shlex
import subprocess
import sys
import tempfile
from typing import Any

BENCH_DIR = Path(__file__).resolve().parent
REPO_ROOT = BENCH_DIR.parents[1]
CASES = REPO_ROOT / "bench" / "cases"
for folder in (BENCH_DIR, REPO_ROOT / "tools" / "reference", CASES / "vbgrep", CASES / "source_search"):
    if str(folder) not in sys.path:
        sys.path.insert(0, str(folder))

import bench_runner  # noqa: E402
import gen_log  # noqa: E402
import gen_source  # noqa: E402
from pack_xlsm import pack_xlsm  # noqa: E402

POWERSHELL = "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"
WARMUPS = 5
PAIRS = 20
LAUNCHES = 10
# A shorter batch says more about the noise of the machine than about the program.
SHORTEST_BATCH_MS = 200
SESSION_TIMEOUT_SECONDS = 580
# What vb.exe is built from. The folder on the host is named after it.
BUILD_INPUTS = ("apps/cli", "formats", "pkg", "package.lock", "workspace.blood")
FAMILIAR = {
    "fib_recursive": "Fibonacci(20), 300 times",
    "long_loop_sum": "Loop of 40.4 million steps",
    "text_transforms": "Text functions, 100 rounds",
    "array_byref": "Arrays and `ByRef`, 4,000 rounds",
    "class_collection": "200,000 objects in Collections",
    "vbgrep": "100 searches of a 50 MB log",
    "source_search": "60 searches for `pub fn` in 48 MB of source",
}

BUDGET = ["--max-instructions", "100000000000", "--max-storage-bytes", "1000000000"]
GREP_ARGS = [*BUDGET, "--arg-file", "log.txt", "--arg", "NEEDLE_A"]
SOURCE_ARGS = [*BUDGET, "--arg-file", "source.txt", "--arg", '"pub fn"']
WORKLOADS: tuple[dict[str, Any], ...] = (
    {
        "id": "fib_recursive",
        "files": ["fib_batch.bas", "WindowsFib.bas"],
        "entry": "WindowsFib.FibBatch",
        "nothing": "WindowsFib.FibNothing",
        "options": BUDGET,
        "expected": "2029500",
    },
    {
        "id": "long_loop_sum",
        "files": ["loop_sum.bas", "WindowsLoop.bas"],
        "entry": "WindowsLoop.LoopBatch",
        "nothing": "WindowsLoop.LoopNothing",
        "options": BUDGET,
        "expected": "70658252",
    },
    {
        "id": "vbgrep",
        "files": ["vbgrep.bas", "WindowsGrep.bas"],
        "entry": "WindowsGrep.GrepBatch",
        "nothing": "WindowsGrep.GrepNothing",
        "options": GREP_ARGS,
        "expected": "502",
    },
    {
        "id": "source_search",
        "files": ["vbgrep.bas", "WindowsSource.bas"],
        "entry": "WindowsSource.SourceBatch",
        "nothing": "WindowsSource.SourceNothing",
        "options": SOURCE_ARGS,
        "expected": "10224",
    },
    {
        "id": "text_transforms",
        "files": ["TextTransforms.bas", "WindowsText.bas"],
        "entry": "WindowsText.TextBatch",
        "nothing": "WindowsText.TextNothing",
        "options": BUDGET,
        "expected": "924276",
    },
    {
        "id": "array_byref",
        "files": ["ArrayWork.bas", "WindowsArrays.bas"],
        "entry": "WindowsArrays.ArrayBatch",
        "nothing": "WindowsArrays.ArrayNothing",
        "options": BUDGET,
        "expected": "77220",
    },
    {
        "id": "class_collection",
        "files": ["AccountWork.bas", "Account.cls", "WindowsClasses.bas"],
        "entry": "WindowsClasses.ClassBatch",
        "nothing": "WindowsClasses.ClassNothing",
        "options": BUDGET,
        "expected": "435887",
    },
)
SOURCES = {
    "fib_batch.bas": "bench/cases/fib_recursive/fib_batch.bas",
    "loop_sum.bas": "bench/cases/long_loop_sum/loop_sum.bas",
    "vbgrep.bas": "bench/cases/vbgrep/vbgrep.bas",
    "TextTransforms.bas": "bench/cases/text_transforms/TextTransforms.bas",
    "ArrayWork.bas": "bench/cases/array_byref/ArrayWork.bas",
    "AccountWork.bas": "bench/cases/class_collection/AccountWork.bas",
    "Account.cls": "bench/cases/class_collection/Account.cls",
    "hello.bas": "tests/examples/hello.bas",
    **{
        f"{name}.bas": f"bench/windows/{name}.bas"
        for name in ("WindowsFib", "WindowsLoop", "WindowsGrep", "WindowsSource", "WindowsText", "WindowsArrays", "WindowsClasses", "ExcelTimer", "ExcelHello")
    },
}


class Host:
    """The Windows machine, reached through SSH into WSL."""

    def __init__(self, alias: str) -> None:
        self.alias = alias
        self.windows_base = self.run(f"{POWERSHELL} -NoProfile -Command '[Console]::Write($env:LOCALAPPDATA)'").strip()
        if not self.windows_base:
            raise RuntimeError("could not read LOCALAPPDATA on the reference host")
        self.windows_base += "\\visualblood-ref"
        self.base = self.run(f"wslpath -u {shlex.quote(self.windows_base)}").strip()

    def fetch(self, command: str, data: bytes | None = None, timeout: float = 60, check: bool = True) -> bytes:
        """The output of a command as it is."""
        done = subprocess.run(
            ["ssh", "-o", "BatchMode=yes", "-o", "ConnectTimeout=15", self.alias, command],
            input=data if data is not None else b"",
            capture_output=True,
            timeout=timeout,
            check=False,
        )
        if check and done.returncode != 0:
            text = (done.stdout + done.stderr).decode("utf-8", "replace")
            raise RuntimeError(f"the reference host failed ({done.returncode}): {text}")
        return done.stdout

    def run(self, command: str, data: bytes | None = None, timeout: float = 60, check: bool = True) -> str:
        return self.fetch(command, data, timeout, check).decode("utf-8", "replace").replace("\r", "")


def git(*args: str) -> bytes:
    return subprocess.run(["git", "-C", str(REPO_ROOT), *args], capture_output=True, check=True).stdout


def build_id() -> str:
    """Digest of the committed files that vb.exe is built from."""
    return hashlib.sha256(git("rev-parse", *(f"HEAD:{path}" for path in BUILD_INPUTS))).hexdigest()[:16]


def build_vb(host: Host) -> str:
    """Build vb.exe on the host unless this source was built before. Returns its folder under `base`."""
    folder = f"src/{build_id()}"
    target = shlex.quote(f"{host.base}/{folder}")
    if host.run(f"test -f {target}/vb.exe && echo yes || true").strip() != "yes":
        archive = gzip.compress(git("-c", "core.autocrlf=false", "archive", "--format=tar", "HEAD"))
        host.run(f"mkdir -p {target} && tar xzf - -C {target}", data=archive)
        script = f"""
$ErrorActionPreference = 'Continue'
$root = '{host.windows_base}'
$env:PATH = "$root\\blood-0.0.23\\bin;$env:ProgramFiles\\LLVM\\bin;$env:PATH"
Set-Location "$root\\{folder.replace('/', chr(92))}"
blood pkg fetch
if ($LASTEXITCODE -eq 0) {{ blood build cli.main --opt 3 --lto thin -o vb.exe }}
exit $LASTEXITCODE
"""
        host.run(f"cat > {target}/build.ps1", data=script.encode("ascii"))
        path = f"{host.windows_base}\\{folder.replace('/', chr(92))}\\build.ps1"
        print(host.run(f"{POWERSHELL} -NoProfile -ExecutionPolicy Bypass -File {shlex.quote(path)}", timeout=300).strip())
    return folder


def stage(work: Path) -> dict[str, Any]:
    """Write the files of a session, from committed sources, and return its configuration."""
    digests = {}
    for name, path in SOURCES.items():
        data = git("show", f"HEAD:{path}")
        digests[name] = hashlib.sha256(data).hexdigest()
        if b"Attribute VB_Name" not in data:
            # Office stores the name of a module in its first line.
            data = f'Attribute VB_Name = "{Path(name).stem}"\n'.encode() + data
        (work / name).write_bytes(data)
    timed = [name for name in SOURCES if name not in ("hello.bas", "ExcelHello.bas")]
    pack_xlsm([work / name for name in timed], work / "r02.xlsm")
    pack_xlsm([work / "hello.bas", work / "ExcelHello.bas"], work / "hello.xlsm")
    log = gen_log.generate()
    (work / "log.txt").write_bytes(log)
    source = gen_source.generate()
    (work / "source.txt").write_bytes(source)

    def arguments(workload: dict[str, Any], entry: str) -> str:
        return " ".join(["run", *workload["files"], "--entry", entry, *workload["options"]])

    return {
        "warmups": WARMUPS,
        "pairs": PAIRS,
        "launches": LAUNCHES,
        "source_revision": git("rev-parse", "HEAD").decode().strip(),
        "build_id": build_id(),
        "canonical_sha256": digests,
        "text_bytes": len(log) + len(source),
        "hello_arguments": "run hello.bas",
        "workloads": [
            {
                "id": w["id"],
                "arguments": arguments(w, w["entry"]),
                "nothing_arguments": arguments(w, w["nothing"]),
                "expected": w["expected"],
            }
            for w in WORKLOADS
        ],
    }


def run_session(alias: str) -> Path:
    host = Host(alias)
    folder = build_vb(host)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    run_id = f"vbr02-{stamp}-{os.getpid()}"
    remote = f"{host.base}/trusted/{run_id}"
    quoted = shlex.quote(remote)
    windows_dir = f"{host.windows_base}\\trusted\\{run_id}"
    capture = REPO_ROOT / "tests" / "captures" / f"windows-r02-{stamp}.json"
    with tempfile.TemporaryDirectory(prefix="vb-r02-") as name:
        work = Path(name)
        config = stage(work)
        host.run(f"mkdir -p {quoted}")
        try:
            host.run(f"cp {shlex.quote(f'{host.base}/{folder}/vb.exe')} {quoted}/")
            for text in ("log.txt", "source.txt"):
                host.run(f"gzip -d > {quoted}/{text}", data=gzip.compress((work / text).read_bytes(), 6), timeout=180)
            config["staged_sha256"] = {
                path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in sorted(work.iterdir())
            }
            config["staged_sha256"]["vb.exe"] = host.run(f"sha256sum {quoted}/vb.exe").split()[0]
            files = [work / file for file in config["staged_sha256"] if file not in ("log.txt", "source.txt", "vb.exe")]
            (work / "run-config.json").write_text(json.dumps(config, indent=2) + "\n", encoding="utf-8")
            files += [work / "run-config.json", BENCH_DIR / "windows_r02.ps1"]
            subprocess.run(["scp", "-q", "-o", "BatchMode=yes", *map(str, files), f"{alias}:{remote}/"], check=True, timeout=120)
            script = shlex.quote(f"{windows_dir}\\windows_r02.ps1")
            command = f"{POWERSHELL} -NoProfile -ExecutionPolicy Bypass -File {script} -RunDir {shlex.quote(windows_dir)} -Launch"
            print(host.run(command, timeout=SESSION_TIMEOUT_SECONDS).strip())
            raw = host.run(f"cat {quoted}/capture.json", timeout=120)
        finally:
            host.run(f"rm -rf {quoted}", check=False)
    capture.parent.mkdir(parents=True, exist_ok=True)
    capture.write_text(raw.lstrip("\ufeff"), encoding="utf-8")
    return capture


# ---- Report ----


def spread(values: list[float]) -> dict[str, float]:
    ordered = sorted(float(value) for value in values)
    return {
        "median": bench_runner.percentile(ordered, 50),
        "q1": bench_runner.percentile(ordered, 25),
        "q3": bench_runner.percentile(ordered, 75),
        "min": ordered[0],
        "max": ordered[-1],
    }


def compare_pairs(excel_ms: list[float], vb_ms: list[float]) -> dict[str, Any]:
    ratios = [reference / candidate for reference, candidate in zip(excel_ms, vb_ms, strict=True)]
    low, high = bench_runner.bootstrap_median_ci(ratios, seed=bench_runner.DEFAULT_SEED)
    band = bench_runner.equivalence_band(bench_runner.DEFAULT_THRESHOLD_PCT)
    return {
        "excel_ms": spread(excel_ms),
        "vb_ms": spread(vb_ms),
        "ratio": bench_runner.median(ratios),
        "ratio_low": low,
        "ratio_high": high,
        "verdict": bench_runner.classify_verdict(low, high, *band),
    }


def summarize(capture: dict[str, Any]) -> dict[str, Any]:
    """Check every sample of a session and reduce it to medians and ratios."""
    frequency = capture["timer_frequency_hz"]
    config = capture["config"]

    def vb_ms(sample: dict[str, Any], expected: str) -> float:
        if sample["output"].strip() != expected:
            raise ValueError(f"vb.exe printed {sample['output']!r} instead of {expected!r}")
        return positive(sample["start"], sample["stop"])

    def excel_ms(sample: str, expected: str) -> float:
        start, stop, kind, value = sample.split("|")
        if (kind, value) != ("Long", expected):
            raise ValueError(f"Excel returned {kind} {value!r} instead of Long {expected!r}")
        return positive(int(start), int(stop))

    def positive(start: int, stop: int) -> float:
        if stop <= start:
            raise ValueError("a sample has no duration")
        return (stop - start) * 1000 / frequency

    workloads = {}
    for workload in config["workloads"]:
        data = capture["workloads"][workload["id"]]
        expected = workload["expected"]
        if len(data["pairs"]) != config["pairs"] or len(data["warmups"]) != config["warmups"]:
            raise ValueError(f"{workload['id']}: samples are missing")
        if [pair["first"] for pair in data["pairs"]] != ["excel" if i % 2 == 0 else "vb" for i in range(config["pairs"])]:
            raise ValueError(f"{workload['id']}: the order of the pairs is wrong")
        for sample in data["warmups"]:
            excel_ms(sample["excel"], expected)
            vb_ms(sample["vb"], expected)
        result = compare_pairs(
            [excel_ms(pair["excel"], expected) for pair in data["pairs"]],
            [vb_ms(pair["vb"], expected) for pair in data["pairs"]],
        )
        if min(result["excel_ms"]["median"], result["vb_ms"]["median"]) < SHORTEST_BATCH_MS:
            raise ValueError(f"{workload['id']}: a batch takes less than {SHORTEST_BATCH_MS} ms")
        result["vb_nothing_ms"] = spread([vb_ms(sample, "0") for sample in data["vb_nothing"]])
        result["busy_percent"] = [data["background_busy_percent_before"], data["background_busy_percent_after"]]
        workloads[workload["id"]] = result

    launches = capture["launches"]
    if len(launches) != config["launches"]:
        raise ValueError("cold starts are missing")
    for launch in launches:
        if launch["excel"]["output"] != "main-returned":
            raise ValueError("Excel did not finish hello.bas")
    mib = 1024 * 1024
    launch = compare_pairs(
        [positive(run["excel"]["start"], run["excel"]["stop"]) for run in launches],
        [vb_ms(run["vb"], "Hello, Visual Blood") for run in launches],
    )
    launch["excel_peak_mib"] = spread([run["excel"]["peak_working_set_bytes"] / mib for run in launches])
    launch["vb_peak_mib"] = spread([run["vb"]["peak_working_set_bytes"] / mib for run in launches])
    return {"workloads": workloads, "launch": launch}


def render(captures: list[dict[str, Any]]) -> str:
    """Markdown tables of two sessions."""
    first, second = captures
    for key in ("office", "vb_program_bytes", "vb_version"):
        if first[key] != second[key]:
            raise ValueError(f"the sessions differ in {key}")
    if first["config"]["staged_sha256"] != second["config"]["staged_sha256"]:
        raise ValueError("the sessions ran different files")
    if first["captured_at_utc"] == second["captured_at_utc"]:
        raise ValueError("this is the same session twice")
    lines = [
        "| Workload | Session | Excel, in VBA | `vb.exe`, whole process | of which start and compile | Excel / `vb.exe` (95% interval) | Result for `vb.exe` |",
        "|---|---:|---:|---:|---:|---:|---|",
    ]
    summaries = [summarize(capture) for capture in captures]

    def duration(stats: dict[str, float]) -> str:
        return f"{stats['median']:.1f} ms ({stats['q1']:.1f} to {stats['q3']:.1f})"

    def ratio(result: dict[str, Any]) -> str:
        return f"{result['ratio']:.2f} ({result['ratio_low']:.2f} to {result['ratio_high']:.2f})"

    for name in FAMILIAR:
        for number, summary in enumerate(summaries, 1):
            r = summary["workloads"][name]
            lines.append(
                f"| {FAMILIAR[name] if number == 1 else ''} | {number} | {duration(r['excel_ms'])} | {duration(r['vb_ms'])} | "
                f"{r['vb_nothing_ms']['median']:.1f} ms | {ratio(r)} | {r['verdict']} |"
            )
    lines += [
        "",
        "| Cold start of hello.bas | Session | Excel | `vb.exe` | Excel / `vb.exe` (95% interval) | Peak memory, Excel | Peak memory, `vb.exe` |",
        "|---|---:|---:|---:|---:|---:|---:|",
    ]
    for number, summary in enumerate(summaries, 1):
        r = summary["launch"]
        lines.append(
            f"| {'New process each time' if number == 1 else ''} | {number} | {duration(r['excel_ms'])} | {duration(r['vb_ms'])} | {ratio(r)} | "
            f"{r['excel_peak_mib']['median']:.1f} MiB | {r['vb_peak_mib']['median']:.1f} MiB |"
        )
    lines.append("")
    for number, (capture, summary) in enumerate(zip(captures, summaries), 1):
        busy = [value for r in summary["workloads"].values() for value in r["busy_percent"]]
        lines.append(f"Session {number}: {capture['captured_at_utc']}, other programs used {min(busy):.0f}% to {max(busy):.0f}% of the processors")
    environment = dict(first["environment"])
    lines += [json.dumps({**environment, **first["office"], "vb_program_bytes": first["vb_program_bytes"], "vb_version": first["vb_version"], "vb_sha256": first["config"]["staged_sha256"]["vb.exe"], "build_id": first["config"]["build_id"]}, indent=2)]
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("run")
    report = commands.add_parser("report")
    report.add_argument("captures", nargs=2, type=Path)
    args = parser.parse_args(argv)
    try:
        if args.command == "run":
            alias = os.environ.get("VB_REF_HOST")
            if not alias:
                raise RuntimeError("set VB_REF_HOST to the SSH alias of the Windows reference host")
            path = run_session(alias)
            summarize(json.loads(path.read_text(encoding="utf-8")))
            print(f"Saved a valid session: {path.relative_to(REPO_ROOT)}")
        else:
            print(render([json.loads(path.read_text(encoding="utf-8")) for path in args.captures]))
    except (OSError, RuntimeError, ValueError, KeyError, subprocess.SubprocessError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
