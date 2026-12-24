#!/usr/bin/env python3
"""Run the tasks of tests/tasks with the vb program, from outside, and compare everything they do.

    tools/check_tasks.py [--vb target/vb] [--update] [TASK ...]
    VB_REF_HOST=<ssh-alias> tools/check_tasks.py --windows [TASK ...]

A task is a folder with a manifest.toml, its programs and inputs, and the output that vb must give in
stdout.txt and stderr.txt. A missing file stands for no output. The manifest has:

    description         one sentence
    command             the arguments of vb, run in a copy of the folder
    exit                exit code, 0 if left out
    timeout_seconds     2 if left out. A watchdog kills a program that takes longer
    max_rss_mib         128 if left out. The same watchdog kills a program that takes more memory
    [pack]              Office files to make from modules, because none is tracked in Git
    [make]              files made of a repeated text, and `last`, bytes in hex after it
    [damage]            what to break: `keep`, a part of the file, or `member`, `at` and `bytes`

Every task runs twice, and both runs must be the same. --windows does all of this with vb.exe, built
from the last commit on the Windows machine. --update writes what vb gives now: read the difference.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field
import io
import json
import os
from pathlib import Path
import shlex
import shutil
import subprocess
import sys
import tarfile
import tempfile
import threading
import time
import tomllib
from typing import Any
import zipfile

TOOLS = Path(__file__).resolve().parent
REPO_ROOT = TOOLS.parent
TASKS = REPO_ROOT / "tests" / "tasks"
for folder in (TOOLS / "reference", TOOLS / "bench"):
    if str(folder) not in sys.path:
        sys.path.insert(0, str(folder))

from pack_docm import pack_docm  # noqa: E402
from pack_xlsm import pack_xlsm  # noqa: E402

ROUNDS = 2
POLL_SECONDS = 0.005
MIB = 1024 * 1024
# A program that floods the terminal must not fill the memory of this one.
MAX_OUTPUT = 4 * MIB
FIELDS = {"description", "command", "exit", "timeout_seconds", "max_rss_mib", "pack", "make", "damage"}


@dataclass(frozen=True)
class Task:
    name: str
    folder: Path
    command: list[str]
    exit_code: int = 0
    timeout: float = 2.0
    max_rss_mib: float = 128
    pack: dict[str, list[str]] = field(default_factory=dict)
    make: dict[str, dict[str, Any]] = field(default_factory=dict)
    damage: dict[str, dict[str, Any]] = field(default_factory=dict)

    def expected(self, stream: str) -> str:
        path = self.folder / f"{stream}.txt"
        return path.read_bytes().decode("utf-8").replace("\r\n", "\n") if path.is_file() else ""


@dataclass(frozen=True)
class Outcome:
    exit_code: int | None
    stdout: str
    stderr: str
    seconds: float
    peak_mib: float
    killed: str = ""


def load(folder: Path) -> Task:
    data = tomllib.loads((folder / "manifest.toml").read_text(encoding="utf-8"))
    if unknown := set(data) - FIELDS:
        raise ValueError(f"{folder.name}: unknown fields {sorted(unknown)}")
    if not data.get("description") or not data.get("command"):
        raise ValueError(f"{folder.name}: the manifest needs a description and a command")
    return Task(
        folder.name, folder, data["command"], data.get("exit", 0), data.get("timeout_seconds", 2.0),
        data.get("max_rss_mib", 128), data.get("pack", {}), data.get("make", {}), data.get("damage", {}),
    )


def damaged(data: bytes, how: dict[str, Any]) -> bytes:
    """The file with the damage that a manifest asks for."""
    if "keep" in how:
        return data[: int(len(data) * how["keep"])]
    broken = io.BytesIO()
    new = bytes.fromhex(how["bytes"])
    with zipfile.ZipFile(io.BytesIO(data)) as old, zipfile.ZipFile(broken, "w", zipfile.ZIP_DEFLATED) as out:
        for name in old.namelist():
            part = old.read(name)
            if name == how["member"]:
                part = part[: how["at"]] + new + part[how["at"] + len(new) :]
            out.writestr(zipfile.ZipInfo(name), part)
    return broken.getvalue()


def stage(task: Task, target: Path) -> None:
    """Copy the task without its answers, and make the files that Git does not have."""
    shutil.copytree(task.folder, target, ignore=shutil.ignore_patterns("manifest.toml", "stdout.txt", "stderr.txt"))
    for name, modules in task.pack.items():
        packer = pack_docm if name.endswith(".docm") else pack_xlsm
        packer([target / module for module in modules], target / name)
    for name, how in task.make.items():
        (target / name).write_bytes(how["text"].encode() * how["times"] + bytes.fromhex(how.get("last", "")))
    for name, how in task.damage.items():
        (target / name).write_bytes(damaged((target / name).read_bytes(), how))


def resident_mib(pid: int) -> float:
    """Memory that a process has in use, or 0 when it is gone or the system does not tell."""
    try:
        pages = int(Path(f"/proc/{pid}/statm").read_text().split()[1])
    except (OSError, IndexError, ValueError):
        return 0
    return pages * os.sysconf("SC_PAGE_SIZE") / MIB


def run_guarded(command: list[str], folder: Path, timeout: float, max_rss_mib: float) -> Outcome:
    """Run a program and kill it when it takes too long, too much memory or prints too much."""
    start = time.monotonic()
    process = subprocess.Popen(
        command, cwd=folder, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.PIPE, start_new_session=True
    )
    texts = {"stdout": bytearray(), "stderr": bytearray()}

    def read(name: str) -> None:
        stream = getattr(process, name)
        while part := stream.read1(65536):
            if len(texts[name]) <= MAX_OUTPUT:
                texts[name] += part

    readers = [threading.Thread(target=read, args=(name,), daemon=True) for name in texts]
    for reader in readers:
        reader.start()
    peak, killed = 0.0, ""
    # wait4 also gives the highest memory use, so a short peak between two looks is found too.
    while True:
        pid, status, usage = os.wait4(process.pid, os.WNOHANG)
        if pid:
            break
        now = resident_mib(process.pid)
        peak = max(peak, now)
        if time.monotonic() - start > timeout:
            killed = f"killed after {timeout:g} seconds"
        elif now > max_rss_mib:
            killed = f"killed at {now:.0f} MiB"
        elif max(map(len, texts.values())) > MAX_OUTPUT:
            killed = "killed because it printed too much"
        if killed:
            process.kill()
            _, status, usage = os.wait4(process.pid, 0)
            break
        time.sleep(POLL_SECONDS)
    seconds = time.monotonic() - start
    process.returncode = os.waitstatus_to_exitcode(status)
    for reader in readers:
        reader.join(5)
    process.stdout.close()
    process.stderr.close()
    # Linux counts in KiB and macOS in bytes. The count starts with what this program had when it
    # made the process, so a value near 20 MiB says nothing about vb.
    peak = max(peak, usage.ru_maxrss / (MIB if sys.platform == "darwin" else 1024))
    stdout, stderr = (bytes(texts[name]).decode("utf-8", "replace") for name in ("stdout", "stderr"))
    return Outcome(None if killed else process.returncode, stdout, stderr, seconds, peak, killed)


def problems(task: Task, got: Outcome) -> list[str]:
    """What is wrong with a run, one text for each finding."""
    found = []
    if got.killed:
        found.append(got.killed)
    elif got.exit_code != task.exit_code:
        found.append(f"exit code {got.exit_code} instead of {task.exit_code}")
    if got.peak_mib > task.max_rss_mib and not got.killed:
        found.append(f"took {got.peak_mib:.0f} MiB, and {task.max_rss_mib:g} are allowed")
    if got.seconds > task.timeout and not got.killed:
        found.append(f"took {got.seconds:.2f} s, and {task.timeout:g} are allowed")
    for name, actual in (("stdout", got.stdout), ("stderr", got.stderr)):
        if actual != task.expected(name):
            found.append(f"{name} differs\n--- expected\n{task.expected(name)}--- now\n{actual}")
    return found


def run_here(tasks: list[Task], vb: Path) -> dict[str, list[Outcome]]:
    results = {}
    with tempfile.TemporaryDirectory(prefix="vb-tasks-") as name:
        for task in tasks:
            target = Path(name) / task.name
            stage(task, target)
            results[task.name] = [run_guarded([str(vb), *task.command], target, task.timeout, task.max_rss_mib) for _ in range(ROUNDS)]
    return results


def run_on_windows(tasks: list[Task], alias: str) -> dict[str, list[Outcome]]:
    """The same with vb.exe. check_tasks.ps1 has the watchdog there."""
    import run_windows_r02 as windows

    if windows.git("status", "--porcelain", "--", *windows.BUILD_INPUTS).strip():
        raise RuntimeError("commit the changes to vb first, because the last commit is built")
    host = windows.Host(alias)
    built = windows.build_vb(host)
    remote = f"{host.base}/runs/tasks-{os.getpid()}"
    quoted = shlex.quote(remote)
    with tempfile.TemporaryDirectory(prefix="vb-tasks-") as name:
        work = Path(name)
        for task in tasks:
            stage(task, work / task.name)
        plan = [{"name": t.name, "arguments": subprocess.list2cmdline(t.command), "timeout_ms": int(t.timeout * 1000), "max_bytes": int(t.max_rss_mib * MIB)} for t in tasks]
        (work / "plan.json").write_text(json.dumps({"rounds": ROUNDS, "tasks": plan}), encoding="utf-8")
        shutil.copy(TOOLS / "check_tasks.ps1", work)
        archive = io.BytesIO()
        with tarfile.open(fileobj=archive, mode="w:gz") as tar:
            tar.add(work, arcname=".")
    try:
        host.run(f"mkdir -p {quoted} && tar xzf - -C {quoted} && cp {shlex.quote(f'{host.base}/{built}/vb.exe')} {quoted}/", data=archive.getvalue())
        script = f"{host.windows_base}\\runs\\{Path(remote).name}\\check_tasks.ps1"
        host.run(f"{windows.POWERSHELL} -NoProfile -ExecutionPolicy Bypass -File {shlex.quote(script)}", timeout=60 + sum(t.timeout for t in tasks) * ROUNDS * 2)
        raw = json.loads(host.run(f"cat {quoted}/results.json").lstrip("\ufeff"))
    finally:
        host.run(f"rm -r {quoted}", check=False)

    def outcome(run: dict[str, Any]) -> Outcome:
        # The program prints the same lines, and names files as the system does.
        stdout, stderr = (run[name].replace("\r\n", "\n") for name in ("stdout", "stderr"))
        return Outcome(None if run["killed"] else run["exit"], stdout, stderr, run["ms"] / 1000, run["peak_bytes"] / MIB, run["killed"])

    return {name: [outcome(run) for run in runs] for name, runs in raw.items()}


def report(tasks: list[Task], results: dict[str, list[Outcome]]) -> int:
    failed = 0
    for task in tasks:
        runs = results[task.name]
        found = [problem for run in runs for problem in problems(task, run)]
        if len(runs) != ROUNDS:
            found.append(f"ran {len(runs)} times instead of {ROUNDS}")
        failed += bool(found)
        slowest, largest = max(run.seconds for run in runs), max(run.peak_mib for run in runs)
        print(f"{'FAIL' if found else 'ok  '} {task.name:<18} exit {runs[0].exit_code}  {slowest * 1000:6.0f} ms  {largest:5.1f} MiB")
        for problem in dict.fromkeys(found):
            print(f"     {problem}")
    print(f"Tasks: {len(tasks) - failed} of {len(tasks)} pass, each in {ROUNDS} runs")
    return 1 if failed else 0


def update(tasks: list[Task], results: dict[str, list[Outcome]]) -> None:
    for task in tasks:
        for name in ("stdout", "stderr"):
            text = getattr(results[task.name][0], name)
            path = task.folder / f"{name}.txt"
            if text:
                path.write_text(text, encoding="utf-8", newline="\n")
            else:
                path.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("tasks", nargs="*", metavar="TASK")
    parser.add_argument("--vb", type=Path, default=REPO_ROOT / "target" / "vb")
    parser.add_argument("--windows", action="store_true", help="use vb.exe on the machine that VB_REF_HOST names")
    parser.add_argument("--update", action="store_true", help="write the output of vb as the expected one")
    args = parser.parse_args(argv)
    try:
        tasks = [load(path.parent) for path in sorted(TASKS.glob("*/manifest.toml"))]
        if unknown := set(args.tasks) - {task.name for task in tasks}:
            raise ValueError(f"no such task: {', '.join(sorted(unknown))}")
        tasks = [task for task in tasks if not args.tasks or task.name in args.tasks]
        if not tasks:
            raise ValueError("there are no tasks")
        if args.windows:
            alias = os.environ.get("VB_REF_HOST")
            if not alias:
                raise ValueError("set VB_REF_HOST to the SSH alias of the Windows reference host")
            results = run_on_windows(tasks, alias)
        else:
            results = run_here(tasks, args.vb.resolve())
        if args.update:
            update(tasks, results)
        return report(tasks, results)
    except (OSError, RuntimeError, ValueError, KeyError, subprocess.SubprocessError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
