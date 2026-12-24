#!/usr/bin/env python3
"""Iterative loop benchmark (Python 3 counterpart to loop_sum.bas)."""

from __future__ import annotations

import sys


def loop_sum(limit: int, rounds: int) -> int:
    acc = 0
    for _ in range(rounds):
        for i in range(1, limit + 1):
            if i > 5000:
                acc = acc + i
            else:
                acc = acc - i * 3 + 1
    return acc


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv
    limit = int(args[0]) if len(args) >= 1 else 10007
    rounds = int(args[1]) if len(args) >= 2 else 1009
    print(loop_sum(limit, rounds))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
