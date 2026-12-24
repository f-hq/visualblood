#!/bin/sh
# Build vb, and compare the native programs that `vb build` makes with Excel, cscript.exe and
# `vb run`. The arguments go to check_native.py.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
cd "$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"

mkdir -p target
blood build cli.main -o target/vb
python3 tools/native/check_native.py "$@"
