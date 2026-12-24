#!/bin/sh
# Assemble the playground in target/web and serve it.
#
# Usage: demo/web/serve.sh [--assemble-only]
# HOST and PORT select the address. The default is 127.0.0.1:8098.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/../.." && pwd)"
SITE="$REPO_ROOT/target/web"
cd "$REPO_ROOT"

mkdir -p target "$SITE/examples"
blood build bindings/wasm --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o target/visualblood.wasm
cp target/visualblood.wasm bindings/wasm/visualblood.mjs "$SITE/"
cp demo/web/index.html demo/web/style.css demo/web/app.js demo/web/worker.js "$SITE/"
cp tests/examples/hello.bas bench/cases/fib_recursive/fib_batch.bas demo/web/examples/infinite_loop.bas \
    tests/probes/VbaProbes.bas "$SITE/examples/"
# The rows that Microsoft Excel returned for VbaProbes.bas. The page compares its own run with them.
cp tests/probes/observations/vba71-win64-excel-en-SG.json "$SITE/examples/VbaProbes.excel.json"
echo "Assembled target/web"
[ "${1:-}" != "--assemble-only" ] || exit 0

exec python3 - "${HOST:-127.0.0.1}" "${PORT:-8098}" "$SITE" <<'PY'
import functools, http.server, sys

class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map,
                      ".mjs": "text/javascript", ".wasm": "application/wasm", ".bas": "text/plain; charset=utf-8"}

    def end_headers(self):
        # Cross-origin isolation gives the page a finer clock. The page also works without it.
        self.send_header("Cross-Origin-Opener-Policy", "same-origin")
        self.send_header("Cross-Origin-Embedder-Policy", "require-corp")
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

host, port, site = sys.argv[1], int(sys.argv[2]), sys.argv[3]
with http.server.ThreadingHTTPServer((host, port), functools.partial(Handler, directory=site)) as server:
    print(f"Serving http://{host}:{port}/ (Ctrl+C stops it)", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
PY
