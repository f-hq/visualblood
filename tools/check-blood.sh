#!/bin/sh
# Verify pinned Blood compiler version, typecheck, lint, test, and build CLI.
set -eu

PINNED_VERSION="0.0.21"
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
blood lint cli engine host ovba vb_cabi vb_wasm
blood test
mkdir -p target
blood build cli.main -o target/vb
./target/vb --version
