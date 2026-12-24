"""Writes the log for the vbgrep case. Usage: gen_log.py FILE

The full log is byte for byte the `log50m` corpus of the Blood benchmark suite
(`bench/README.md` there): 500,000 lines, with NEEDLE_A on every 997th.
"""

import sys
from pathlib import Path

LINES = 500_000
NEEDLE = "NEEDLE_A"
NEEDLE_EVERY = 997
WORDS = ("alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta", "iota", "kappa", "lambda", "mu")
LEVELS = {0: "ERROR", 1: "WARN", 2: "DEBUG"}


def generate(lines: int = LINES) -> bytes:
    """The first `lines` lines. Two small congruential generators give the random fields."""
    s1, s2 = 7, 11
    out = []
    for i in range(lines):
        s1 = (s1 * 251 + 11) % 32749
        s2 = (s2 * 241 + 7) % 32719
        r = s1 * 32719 + s2
        needle = f" {NEEDLE}" if i % NEEDLE_EVERY == 0 else ""
        out.append(
            f"2026-12-10T12:{i // 60 % 60:02}:{i % 60:02}Z level={LEVELS.get(r % 20, 'INFO')} svc=svc-{r % 32:02} "
            f"host=node-{r % 128:03} req={i:07} ms={r % 900 + 1:03} trace={r:08x} msg={WORDS[r % 12]}{needle}\n"
        )
    return "".join(out).encode("ascii")


if __name__ == "__main__":
    Path(sys.argv[1]).write_bytes(generate())
