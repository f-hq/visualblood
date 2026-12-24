#!/bin/sh
# Build vb and run the tasks of tests/tasks with it, each with a watchdog for time and memory.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
cd "$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"

mkdir -p target
blood build cli.main -o target/vb
python3 -m unittest discover -s tools -p 'test_*.py'
python3 tools/check_tasks.py
