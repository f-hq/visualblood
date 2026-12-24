#!/usr/bin/env python3
"""Compare THIRD_PARTY_LICENSES.md with the lock files and the installed Blood.

Every locked package must be on the page, the crate must have no dependencies, and the license
files of the installed Blood must be the ones whose digests the page gives.
"""

from __future__ import annotations

import hashlib
from pathlib import Path
import re
import shutil
import sys

ROOT = Path(__file__).resolve().parents[1]
PAGE = "THIRD_PARTY_LICENSES.md"
NOTICES = ("LICENSE", "THIRD-PARTY-NOTICES.md", "UNICODE-LICENSE.txt")


def locked_packages(text: str) -> set[tuple[str, str, str]]:
    """Name, version and commit of each package in a package.lock."""
    found = set()
    for block in re.findall(r"LockedDep \{(.*?)\n    \}", text, re.DOTALL):
        fields = dict(re.findall(r'^\s*(name|version|commit): "([^"]+)"', block, re.MULTILINE))
        found.add((fields["name"], fields["version"], fields["commit"]))
    return found


def find_problems(page: str, locks: list[str], cargo_lock: str, blood_home: Path) -> list[str]:
    problems = []
    for lock in locks:
        packages = locked_packages(lock)
        if not packages:
            problems.append("a lock file has no packages")
        for name, version, commit in sorted(packages):
            if f"`{name}`" not in page:
                problems.append(f"package {name} is missing")
            if version != "0.1.0" or commit not in page:
                problems.append(f"package {name} has another version or commit")
    crates = re.findall(r'^name = "([^"]+)"$', cargo_lock, re.MULTILINE)
    if crates != ["visualblood"]:
        problems.append(f"the Rust crate has dependencies: {crates}")
    for name in NOTICES:
        path = blood_home / name
        digest = hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else "no such file"
        if f"| `{name}` | `{digest}` |" not in page:
            problems.append(f"{name} of the installed Blood is another file: {digest}")
    return problems


def main() -> int:
    blood = shutil.which("blood")
    if blood is None:
        print("error: blood is not installed", file=sys.stderr)
        return 2
    problems = find_problems(
        (ROOT / PAGE).read_text(encoding="utf-8"),
        [(ROOT / name).read_text(encoding="utf-8") for name in ("package.lock", "apps/vb98/package.lock", "apps/vb98-native/package.lock")],
        (ROOT / "bindings/rust/Cargo.lock").read_text(encoding="utf-8"),
        Path(blood).resolve().parent,
    )
    for problem in problems:
        print(f"{PAGE}: {problem}")
    print(f"License inventory: {len(problems)} problems")
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
