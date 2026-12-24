"""The algorithm of vbgrep.bas in Python. Usage: vbgrep.py FILE NEEDLE"""

import sys


def count_matches(text: str, needle: str) -> int:
    count = 0
    pos = text.find(needle)
    while pos >= 0:
        count += 1
        # One match is enough for a line, so go on after its end.
        pos = text.find("\n", pos)
        if pos < 0:
            break
        pos = text.find(needle, pos + 1)
    return count


if __name__ == "__main__":
    with open(sys.argv[1], encoding="utf-8", newline="") as log:
        print(count_matches(log.read(), sys.argv[2]))
