#!/bin/sh
# Build the C library, then test it from C11 and from Rust.
#
# Leaves libvisualblood.so, libvisualblood.a and the generated header in target/cabi.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$HOME/.cargo/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
OUT="$REPO_ROOT/target/cabi"
C_DIR="$REPO_ROOT/bindings/c"
mkdir -p "$OUT"

for tool in blood clang cargo python3; do
    command -v "$tool" >/dev/null 2>&1 || { echo "Missing '$tool'" >&2; exit 1; }
done

TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-cabi.XXXXXX")"
trap 'rm -rf "$TMP"' EXIT

if grep -q '"bindings/c"' "$REPO_ROOT/workspace.blood"; then
    WS="$REPO_ROOT"
else
    # Build in a temporary workspace while the root workspace does not list the package.
    WS="$TMP/ws"
    mkdir -p "$WS/pkg" "$WS/formats" "$WS/bindings"
    cp -R "$REPO_ROOT/pkg/engine" "$WS/pkg/engine"
    cp -R "$REPO_ROOT/pkg/host" "$WS/pkg/host"
    cp -R "$REPO_ROOT/pkg/runtime" "$WS/pkg/runtime"
    cp -R "$REPO_ROOT/formats/ovba" "$WS/formats/ovba"
    cp -R "$C_DIR" "$WS/bindings/c"
    cp "$REPO_ROOT/package.lock" "$WS/package.lock"
    cat > "$WS/workspace.blood" <<'WSEOF'
Workspace {
    toolchain: "0.0.21"
    members: ["bindings/c", "formats/ovba", "pkg/engine", "pkg/host", "pkg/runtime"]
}
WSEOF
fi

echo "== Blood package"
cd "$WS"
blood check
blood lint vb_cabi
blood test vb_cabi
# The prefix keeps the runtime symbols apart from any other Blood library in the process.
blood build bindings/c --emit cdylib --rt-prefix vb_rt \
    --emit-header "$OUT/visualblood_generated.h" -o "$OUT/libvisualblood.so"
blood build bindings/c --emit staticlib --rt-prefix vb_rt -o "$OUT/libvisualblood.a"

echo "== C11 consumer"
cd "$REPO_ROOT"
python3 tools/reference/pack_xlsm.py -o "$TMP/workbook.xlsm" \
    tests/examples/hello.bas tests/examples/fibonacci.bas
python3 -c 'import sys, zipfile; sys.stdout.buffer.write(zipfile.ZipFile(sys.argv[1]).read("xl/vbaProject.bin"))' \
    "$TMP/workbook.xlsm" > "$TMP/vbaProject.bin"
# What Excel returned for VbaProbes.ProbeReport. Every row ends with CR LF.
python3 -c 'import json, sys
result = json.load(open(sys.argv[1]))["result"]
sys.stdout.buffer.write("".join(row + "\r\n" for row in result["rows"]).encode())' \
    tests/probes/observations/vba71-win64-excel-en-SG.json > "$TMP/probes.txt"

warnings="-Wall -Wextra -Wpedantic -Werror"
# shellcheck disable=SC2086
{
    clang -std=c23 $warnings -I "$C_DIR/include" -I "$OUT" -fsyntax-only "$C_DIR/tests/abi_drift_test.c"
    clang -x c++ -std=c++17 $warnings -fsyntax-only "$C_DIR/include/visualblood.h" -Wno-pragma-once-outside-header
    clang -std=c99 $warnings -x c -fsyntax-only "$C_DIR/include/visualblood.h"
    clang -std=c11 $warnings -D_DEFAULT_SOURCE -I "$C_DIR/include" "$C_DIR/tests/c_consumer_test.c" \
        "$OUT/libvisualblood.so" -Wl,-rpath,"$OUT" -lpthread -o "$TMP/shared"
    sanitize="-g -fsanitize=address,undefined -fno-sanitize-recover=all"
    clang -std=c11 $warnings -D_DEFAULT_SOURCE $sanitize -I "$C_DIR/include" "$C_DIR/tests/c_consumer_test.c" \
        "$OUT/libvisualblood.so" -Wl,-rpath,"$OUT" -lpthread -o "$TMP/shared-sanitized"
    clang -std=c11 $warnings -D_DEFAULT_SOURCE $sanitize -I "$C_DIR/include" "$C_DIR/tests/c_consumer_test.c" \
        "$OUT/libvisualblood.a" -lm -lpthread -o "$TMP/static-sanitized"
}
export ASAN_OPTIONS=detect_leaks=1 UBSAN_OPTIONS=print_stacktrace=1
for build in shared shared-sanitized static-sanitized; do
    printf '%s library: ' "$build"
    "$TMP/$build" tests/examples/hello.bas tests/examples/fibonacci.bas \
        "$TMP/workbook.xlsm" "$TMP/vbaProject.bin" tests/probes/VbaProbes.bas "$TMP/probes.txt"
done

echo "== Rust wrapper"
cd "$REPO_ROOT/bindings/rust"
export VISUALBLOOD_LIB_DIR="$OUT" VISUALBLOOD_TEST_XLSM="$TMP/workbook.xlsm" \
    VISUALBLOOD_TEST_PROBES="$TMP/probes.txt"
cargo fmt --check
cargo clippy --locked --all-targets -- -D warnings -W clippy::pedantic
cargo test --locked --quiet
echo "C ABI check: PASS"
