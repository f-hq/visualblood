#!/bin/sh
# Build the WebAssembly engine, print its exact size, and test it in Node.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
OUT_WASM="$REPO_ROOT/target/visualblood.wasm"
cd "$REPO_ROOT"

for tool in blood wasm-ld node gzip; do
    command -v "$tool" >/dev/null 2>&1 || { echo "Missing '$tool'" >&2; exit 1; }
done

mkdir -p target
blood lint vb_wasm
blood build bindings/wasm --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o "$OUT_WASM"

echo "Raw bytes:       $(wc -c < "$OUT_WASM" | tr -d ' ')"
echo "gzip -9 bytes:   $(gzip -9 -n -c "$OUT_WASM" | wc -c | tr -d ' ')"

node bindings/wasm/test_wasm.mjs "$OUT_WASM"
node demo/web/test_games.mjs "$OUT_WASM"
for script in demo/web/*.js; do
    node --check "$script"
done
echo "WebAssembly check: PASS"
