#!/usr/bin/env python3
"""Make one large source file: every Blood file of a fixed commit of this repository, again and again.

    bench/cases/source_search/gen_source.py source.txt

The files are joined in the order of their paths. Bytes that are not ASCII become "?", so Excel and
vb count the same characters. The commit never changes, and so the bytes never do.
"""

from __future__ import annotations

import hashlib
from pathlib import Path
import subprocess
import sys

REPO_ROOT = Path(__file__).resolve().parents[3]
COMMIT = "433d1e3b8d4af417c162ea5a0575a6a32307f396"
COPIES = 36
SHA256 = "239284c359895ab624c3006d021fe19f987a6755bb03ab1022dc084c8d99dc6f"


def git(*args: str) -> bytes:
    return subprocess.run(["git", "-C", str(REPO_ROOT), *args], capture_output=True, check=True).stdout


def generate() -> bytes:
    names = [name for name in git("ls-tree", "-r", "--name-only", COMMIT).decode().splitlines() if name.endswith(".blood")]
    data = b"".join(git("show", f"{COMMIT}:{name}") for name in sorted(names))
    text = bytes(byte if byte < 128 else ord("?") for byte in data) * COPIES
    digest = hashlib.sha256(text).hexdigest()
    if digest != SHA256:
        raise ValueError(f"the source file has another digest: {digest}")
    return text


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("usage: gen_source.py FILE")
    Path(sys.argv[1]).write_bytes(generate())
