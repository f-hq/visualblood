#!/bin/sh
# Run the Word scenarios on MockWordHost and compare them with the capture from Microsoft Word.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
cd "$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
mkdir -p target
blood build word_runner.main -o target/word_runner
python3 tools/diff/check_word_parity.py
