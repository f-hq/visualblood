#!/bin/sh
# Verify pinned Blood compiler version, typecheck, lint, test, build CLI, and
# replay the recorded Excel and VBScript observations.
set -eu

PINNED_VERSION="0.0.23"
export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"

command -v blood >/dev/null 2>&1 || {
    echo "Missing 'blood' compiler (expected $PINNED_VERSION)." >&2
    exit 1
}

ACTUAL_VER="$(blood --version | head -n 1)"
case "$ACTUAL_VER" in
    "blood $PINNED_VERSION" | "blood $PINNED_VERSION "*) ;;
    *)
        echo "Blood compiler version drift: expected 'blood $PINNED_VERSION', got '$ACTUAL_VER'" >&2
        exit 1
        ;;
esac

blood check
blood lint cli codegen engine host launch office ovba runtime vb_cabi vb_wasm vbp word_runner
blood test
mkdir -p target
blood build cli.main -o target/vb
./target/vb --version

PROFILE="vba71-win64-excel-en-SG"
./target/vb run tests/probes/VbaProbes.bas --entry VbaProbes.ProbeReport > target/probes.txt
python3 tools/diff/compare.py \
    --reference "tests/probes/observations/$PROFILE.json" \
    --candidate target/probes.txt \
    --source tests/probes/VbaProbes.bas \
    --profile "$PROFILE" \
    --format scorecard
python3 tools/diff/test_profile_fixtures.py
python3 tools/diff/test_letters.py
python3 tools/diff/test_run_conformance.py
python3 tools/diff/run_conformance.py --profile all
