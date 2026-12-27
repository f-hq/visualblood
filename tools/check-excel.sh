#!/bin/sh
# Run the Excel host scenarios on MockExcelHost and compare them with the capture from Microsoft Excel.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
cd "$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
mkdir -p target
blood build word_runner.main -o target/word_runner
python3 tools/diff/check_excel_parity.py
python3 tools/diff/check_fileio_parity.py
