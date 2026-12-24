#!/usr/bin/env python3
"""Run the commands of docs/COMPATIBILITY.md in a folder and compare their output.

Usage: tools/check_examples.py FOLDER

FOLDER is a checkout with target/vb. Each ```console block of the page holds commands after `$ `,
each with the output that it must give, standard error included. `[exit N]` as the last line stands
for an exit code other than 0. Every command runs twice, so an output that changes is found too.
"""

from __future__ import annotations

from pathlib import Path
import os
import re
import subprocess
import sys

PAGE = Path(__file__).resolve().parents[1] / "docs" / "COMPATIBILITY.md"
TIMEOUT_SECONDS = 30
ROUNDS = 2


def read_examples(text: str) -> list[tuple[str, str]]:
    """Commands with their expected output, in the order of the page."""
    examples: list[tuple[str, str]] = []
    for block in re.findall(r"^```console\n(.*?)^```$", text, re.MULTILINE | re.DOTALL):
        if not block.startswith("$ "):
            raise ValueError("a console block does not start with a command")
        for part in re.split(r"^\$ ", block, flags=re.MULTILINE)[1:]:
            command, _, output = part.partition("\n")
            examples.append((command, output))
    return examples


def run(command: str, folder: Path) -> str:
    environment = {**os.environ, "PATH": f"{folder / 'target'}{os.pathsep}{os.environ['PATH']}"}
    done = subprocess.run(
        ["sh", "-c", command],
        cwd=folder,
        env=environment,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        timeout=TIMEOUT_SECONDS,
        check=False,
    )
    output = done.stdout.decode("utf-8")
    if output and not output.endswith("\n"):
        output += "\n"
    return output + (f"[exit {done.returncode}]\n" if done.returncode else "")


def main(argv: list[str]) -> int:
    if len(argv) != 1 or not (Path(argv[0]) / "target" / "vb").is_file():
        print("usage: check_examples.py FOLDER, with a built FOLDER/target/vb", file=sys.stderr)
        return 2
    folder = Path(argv[0]).resolve()
    examples = read_examples(PAGE.read_text(encoding="utf-8"))
    if not examples:
        print("error: the page has no commands", file=sys.stderr)
        return 2
    failed = 0
    for _ in range(ROUNDS):
        for command, expected in examples:
            actual = run(command, folder)
            if actual != expected:
                failed += 1
                print(f"DIFF $ {command}\n--- page\n{expected}--- now\n{actual}")
    print(f"{len(examples)} documented commands, {ROUNDS} rounds, {failed} differences")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
