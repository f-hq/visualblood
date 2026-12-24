#!/usr/bin/env python3
"""Recursive Fibonacci batch benchmark (Python 3 counterpart to fib_batch.bas)."""

from __future__ import annotations

import sys


def fibonacci(n: int) -> int:
    if n < 2:
        return n
    return fibonacci(n - 1) + fibonacci(n - 2)


def batch(n: int, rounds: int) -> int:
    total = 0
    for _ in range(rounds):
        total += fibonacci(n)
    return total


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv
    n = int(args[0]) if len(args) >= 1 else 20
    rounds = int(args[1]) if len(args) >= 2 else 100
    print(batch(n, rounds))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
