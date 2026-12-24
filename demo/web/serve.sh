#!/bin/sh
# Assemble Visual Blood 98 in target/web and serve it.
#
# Usage: demo/web/serve.sh [--assemble-only]
# HOST and PORT select the address. The default is 127.0.0.1:8098.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/../.." && pwd)"
SITE="$REPO_ROOT/target/web"
cd "$REPO_ROOT"

# The desktop, its games and the VBA engine are all in vb98.wasm. The other files only start it.
apps/vb98/build.sh
# What an earlier build left must not be served.
rm -f "$SITE"/* "$SITE"/blood/* 2>/dev/null || true
mkdir -p "$SITE/blood"
cp demo/web/index.html demo/web/style.css demo/web/shell.js demo/web/font.mjs demo/web/favicon.svg target/vb98.wasm "$SITE/"
cp assets/visual-blood-logo.svg "$SITE/logo.svg"
cp target/vb98-host/*.js "$SITE/blood/"
cp demo/web/BLOOD-LICENSE.txt "$SITE/blood/LICENSE.txt"

# Generate Cloudflare Pages / Netlify headers alongside the static bundle.
# no-transform keeps Cloudflare from adding its analytics script to the page, which the page's
# Content Security Policy blocks with a console error.
cat > "$SITE/_headers" <<'HEADERS'
/*
  Cross-Origin-Opener-Policy: same-origin
  Cross-Origin-Embedder-Policy: require-corp
  X-Content-Type-Options: nosniff
  Referrer-Policy: strict-origin-when-cross-origin

/*.wasm
  Content-Type: application/wasm
  Cache-Control: public, max-age=3600

/
  Cache-Control: public, max-age=300, no-transform

/index.html
  Cache-Control: public, max-age=300, no-transform
HEADERS

# Generate a 1200x630 Open Graph preview card in target/web/og-image.png (never tracked in Git).
python3 - "$REPO_ROOT/assets/visual-blood-logo.svg" "$SITE/og-image.png" <<'PY'
import shutil, subprocess, sys, tempfile
from pathlib import Path

logo_svg, out_png = Path(sys.argv[1]), Path(sys.argv[2])
try:
    from PIL import Image, ImageDraw, ImageFont
except ImportError:
    print("Pillow not found; skipping og-image.png generation", file=sys.stderr)
    sys.exit(0)

W, H = 1200, 630
img = Image.new("RGB", (W, H), (17, 3, 6))
draw = ImageDraw.Draw(img)

# Subtle halftone dot background matching the desktop wallpaper.
for y in range(18, H, 18):
    offset = 9 if (y // 18) % 2 else 0
    for x in range(offset, W, 18):
        dx = (x - W / 2) / (W * 0.55)
        dy = (y - H / 2) / (H * 0.65)
        r = max(1.0, 3.0 - (dx * dx + dy * dy) * 2.2)
        c = int(28 + r * 14)
        draw.ellipse((x - r, y - r, x + r, y + r), fill=(c, 6, 12))

# Outer Win98-style crimson frame.
draw.rectangle((28, 28, W - 28, H - 28), outline=(168, 12, 28), width=3)
draw.rectangle((34, 34, W - 34, H - 34), outline=(90, 0, 9), width=1)

# Composite crisp logo via inkscape if available, otherwise draw a bold drop mark.
pasted = False
if shutil.which("inkscape"):
    with tempfile.NamedTemporaryFile(suffix=".png") as tmp:
        res = subprocess.run(
            ["inkscape", str(logo_svg), "--export-type=png", f"--export-filename={tmp.name}", "--export-width=918"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        if res.returncode == 0:
            logo = Image.open(tmp.name).convert("RGBA")
            lx = (W - logo.width) // 2
            ly = 185
            img.paste(logo, (lx, ly), logo)
            pasted = True

if not pasted:
    draw.polygon([(W // 2, 130), (W // 2 + 54, 248), (W // 2, 290), (W // 2 - 54, 248)], fill=(200, 26, 46))

def load_font(size):
    for name in ("DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf", "DejaVuSans.ttf"):
        for base in ("/usr/share/fonts", "/usr/local/share/fonts"):
            for path in Path(base).rglob(name):
                try:
                    return ImageFont.truetype(str(path), size)
                except OSError:
                    pass
    return ImageFont.load_default()

sub_font = load_font(30)
meta_font = load_font(22)
sub = "Classic Visual Basic, written in Blood."
meta = "Zero host imports  \u00b7  github.com/f-hq/visualblood  \u00b7  f-office.org"

sb = draw.textbbox((0, 0), sub, font=sub_font)
draw.text(((W - (sb[2] - sb[0])) // 2, 405), sub, font=sub_font, fill=(243, 223, 225))
mb = draw.textbbox((0, 0), meta, font=meta_font)
draw.text(((W - (mb[2] - mb[0])) // 2, 468), meta, font=meta_font, fill=(217, 165, 172))

img.save(out_png, "PNG", optimize=True)
PY

echo "Assembled target/web"
[ "${1:-}" != "--assemble-only" ] || exit 0

exec python3 - "${HOST:-127.0.0.1}" "${PORT:-8098}" "$SITE" <<'PY'
import functools, http.server, sys

class Handler(http.server.SimpleHTTPRequestHandler):
    extensions_map = {**http.server.SimpleHTTPRequestHandler.extensions_map,
                      ".mjs": "text/javascript", ".wasm": "application/wasm", ".bas": "text/plain; charset=utf-8",
                      ".svg": "image/svg+xml", ".png": "image/png"}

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
