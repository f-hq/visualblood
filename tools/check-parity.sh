#!/bin/sh
# Build the vb program, the C library, the Rust crate and the WebAssembly module, and check that
# all of them give the same results as each other and as Excel.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$HOME/.cargo/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
CABI="$REPO_ROOT/target/cabi"
cd "$REPO_ROOT"

for tool in blood wasm-ld clang cargo node python3; do
    command -v "$tool" >/dev/null 2>&1 || { echo "Missing '$tool'" >&2; exit 1; }
done

mkdir -p "$CABI"
blood build cli.main -o target/vb
blood build bindings/c --emit cdylib --rt-prefix vb_rt -o "$CABI/libvisualblood.so"
blood build bindings/c --emit staticlib --rt-prefix vb_rt -o "$CABI/libvisualblood.a"
blood build bindings/wasm --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o target/visualblood.wasm
clang -std=c11 -Wall -Wextra -Wpedantic -Werror -O1 -I bindings/c/include bindings/c/tests/parity_runner.c \
    "$CABI/libvisualblood.so" -Wl,-rpath,"$CABI" -o "$CABI/parity_runner"
VISUALBLOOD_LIB_DIR="$CABI" cargo build --locked --quiet --manifest-path bindings/rust/Cargo.toml --example parity

python3 tools/diff/check_portable_parity.py
