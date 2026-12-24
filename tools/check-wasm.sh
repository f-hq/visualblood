#!/bin/sh
set -eu

REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
OUT_DIR="$REPO_ROOT/target"
OUT_WASM="$OUT_DIR/visualblood.wasm"

mkdir -p "$OUT_DIR"

echo "Building Visual Blood WASM cdylib..."
TMP_WS="$(mktemp -d "${TMPDIR:-/tmp}/vb-wasm-ws.XXXXXX")"
trap 'rm -rf "$TMP_WS"' EXIT

if grep -q '"bindings/wasm"' "$REPO_ROOT/workspace.blood"; then
  (
    cd "$REPO_ROOT"
    blood build bindings/wasm --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o "$OUT_WASM"
  )
else
  # Build in a temporary workspace without touching root workspace.blood.
  mkdir -p "$TMP_WS/pkg" "$TMP_WS/bindings"
  cp -R "$REPO_ROOT/pkg/engine" "$TMP_WS/pkg/engine"
  cp -R "$REPO_ROOT/bindings/wasm" "$TMP_WS/bindings/wasm"
  cat > "$TMP_WS/workspace.blood" <<'WSEOF'
Workspace {
    toolchain: "0.0.21"
    members: [
        "pkg/engine",
        "bindings/wasm",
    ]
}
WSEOF
  (
    cd "$TMP_WS"
    blood build bindings/wasm --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o "$OUT_WASM"
  )
fi

RAW_BYTES="$(wc -c < "$OUT_WASM" | tr -d ' ')"
GZIP_BYTES="$(gzip -9 -c "$OUT_WASM" | wc -c | tr -d ' ')"
echo "WASM output: $OUT_WASM"
echo "Raw bytes:   $RAW_BYTES"
echo "Gzip bytes:  $GZIP_BYTES"

if command -v node >/dev/null 2>&1; then
  node - "$OUT_WASM" <<'EOF'
const fs = require("fs");
const assert = require("assert");
const wasmPath = process.argv[2];
const bytes = fs.readFileSync(wasmPath);

(async () => {
  const { instance } = await WebAssembly.instantiate(bytes, {});
  const e = instance.exports;
  if (typeof e.__wasm_call_ctors === "function") {
    e.__wasm_call_ctors();
  }
  const ver = e.vb_wasm_version() >>> 0;
  const r25 = e.vb_cint_f64(2.5);
  const r35 = e.vb_cint_f64(3.5);
  const fib10 = e.vb_fib_vm(10);
  console.log(`Node WASM smoke: version=${ver} cint(2.5)=${r25} cint(3.5)=${r35} fib(10)=${fib10}`);
  assert.strictEqual(ver, 1);
  assert.strictEqual(r25, 2);
  assert.strictEqual(r35, 4);
  assert.strictEqual(fib10, 55);
  console.log("Node WASM smoke: PASS");
})().catch((err) => {
  console.error(err);
  process.exit(1);
});
EOF
else
  echo "node not found; skipping runtime smoke check"
fi
