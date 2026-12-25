"""Builds many programs into one native executable, for the checks of `vb build`.

`vb build --emit-blood` writes each program as a Blood package. Here they go side by side into
one workspace, and one run of the Blood compiler makes an executable of all of them. Its first
argument picks the program, and the others go to it. The generated code stays as it is, apart
from the name of the package.
"""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path
import re
import shutil
import subprocess

JOBS = 8
BUILD_TIMEOUT = 600


@dataclass(frozen=True)
class Program:
    name: str
    # Arguments of `vb build`, without the output.
    arguments: list[str]
    folder: Path


@dataclass
class Bundle:
    executable: Path
    numbers: dict[str, int] = field(default_factory=dict)
    # Exit code and messages of each program that `vb build` refused.
    refused: dict[str, tuple[int, str]] = field(default_factory=dict)

    def command(self, name: str) -> list[str]:
        return [str(self.executable), str(self.numbers[name])]


def emit(vb: Path, program: Program, target: Path) -> tuple[int, str]:
    done = subprocess.run(
        [str(vb), "build", *program.arguments, "--emit-blood", str(target)],
        cwd=program.folder, capture_output=True, timeout=BUILD_TIMEOUT, check=False,
    )
    return done.returncode, done.stderr.decode("utf-8", "replace")


def main_source(names: list[str]) -> str:
    lines = [
        "namespace app_main", "", "pub fn main() -> u8 {", "    provide { std.sys.Host } {", "        let args = std.os.args()",
        "        if args.is_empty() { return 2 }", "        let rest = args.view_of()[1..args.len()]",
        "        let limits = engine.Limits.default()", "        match args[0] {",
    ]
    for name in names:
        lines.append(f'            "{name[1:]}" => launch.run_native(rest, limits, |texts, chosen| {name}.run(texts, chosen)),')
    return "\n".join([*lines, "            _ => 2,", "        }", "    }", "}", ""])


def build(vb: Path, programs: list[Program], work: Path, level: str = "0") -> Bundle:
    """Build the programs in the empty folder `work`."""
    with ThreadPoolExecutor(JOBS) as pool:
        results = list(pool.map(lambda item: emit(vb, item[1], work / "emitted" / str(item[0])), enumerate(programs)))
    bundle = Bundle(work / "programs")
    source = work / "workspace"
    names = []
    for number, (program, (code, message)) in enumerate(zip(programs, results)):
        if code != 0:
            bundle.refused[program.name] = (code, message)
            continue
        name = f"p{number}"
        emitted = work / "emitted" / str(number)
        if not names:
            for part in ("runtime", "launch", "app_main", "workspace.blood"):
                source.mkdir(exist_ok=True)
                (shutil.copy if part.endswith(".blood") else shutil.copytree)(emitted / part, source / part)
        (source / name).mkdir()
        for path in (emitted / "vba_prog").iterdir():
            text = re.sub(r"\bvba_prog\b", name, path.read_text(encoding="utf-8"))
            (source / name / path.name).write_text(text, encoding="utf-8")
        names.append(name)
        bundle.numbers[program.name] = number
    if not names:
        return bundle
    workspace = (source / "workspace.blood").read_text(encoding="utf-8")
    members = ", ".join(f'"{name}"' for name in names)
    (source / "workspace.blood").write_text(workspace.replace('"vba_prog"', members), encoding="utf-8")
    package = (source / "app_main" / "package.blood").read_text(encoding="utf-8")
    wanted = "\n".join(f'        Dep {{ name: "{name}", caps: [] }},' for name in names)
    (source / "app_main" / "package.blood").write_text(package.replace('        Dep { name: "vba_prog", caps: [] },', wanted), encoding="utf-8")
    (source / "app_main" / "main.blood").write_text(main_source(names), encoding="utf-8")
    command = ["blood", "build", "app_main.main", "--opt", level, "--db", str(work / "db"), "-o", str(bundle.executable)]
    done = subprocess.run(command, cwd=source, capture_output=True, text=True, timeout=BUILD_TIMEOUT, check=False)
    if done.returncode != 0:
        raise RuntimeError(f"the Blood compiler refused the generated code:\n{(done.stdout + done.stderr)[:4000]}")
    return bundle
