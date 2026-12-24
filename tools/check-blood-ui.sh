#!/bin/sh
# Check, test and build Visual Blood 98, then play it in Chrome, and in Firefox if there is one.
#
# Usage: tools/check-blood-ui.sh [folder for screenshots]
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
SHOTS="${1:+$(mkdir -p "$1" && cd "$1" && pwd)}"
OUT_WASM="$REPO_ROOT/target/vb98.wasm"
cd "$REPO_ROOT"

for tool in blood wasm-ld python3 node gzip "${CHROME:-google-chrome}"; do
    command -v "$tool" >/dev/null 2>&1 || { echo "Missing '$tool'" >&2; exit 1; }
done
[ -z "$(git ls-files '*.wasm')" ] || { echo "A .wasm file is in Git" >&2; exit 1; }

python3 apps/vb98/sync_sources.py --check
python3 tools/render_logo.py --check
apps/vb98/build.sh --workspace-only
(
    cd target/vb98-workspace
    blood check
    blood lint vb98
    blood test vb98
)

# This builds target/vb98.wasm and puts the site into target/web.
demo/web/serve.sh --assemble-only
node -e '
const { readFileSync } = require("node:fs");
const imports = WebAssembly.Module.imports(new WebAssembly.Module(readFileSync(process.argv[1])));
if (imports.length !== 0) throw Error(`vb98.wasm has imports: ${JSON.stringify(imports)}`);
console.log("Imports:         0");
' "$OUT_WASM"
echo "Raw bytes:       $(wc -c < "$OUT_WASM" | tr -d ' ')"
echo "gzip -9 bytes:   $(gzip -9 -n -c "$OUT_WASM" | wc -c | tr -d ' ')"

node --check demo/web/shell.js
node --check demo/web/browsers.mjs
node --test demo/web/test_font.mjs
node demo/web/test_page.mjs ${SHOTS:+"$SHOTS"}
echo "Blood UI check: PASS"
