# Deploying Visual Blood on the web

## TL;DR

Assemble the static bundle into `target/web/` and upload that directory to any static host.
Never commit `target/web/`, `.wasm` files, or generated `.png` previews to Git.

## Assemble the site

Run from the repository root with Blood 0.0.23, `wasm-ld`, and Python 3 on `PATH`:

```sh
sh demo/web/serve.sh --assemble-only
```

This builds `target/vb98.wasm` (zero host imports) and writes a self-contained static directory at `target/web/`:

- `index.html`, `style.css`, `shell.js`, `font.mjs`, `favicon.svg`, `logo.svg`
- `vb98.wasm`
- `blood/*.js` and `blood/LICENSE.txt`
- `og-image.png` (1200×630 preview card, generated at build time when Pillow is installed)
- `_headers` (COOP/COEP, `application/wasm`, and cache headers for Cloudflare Pages and Netlify)

All asset paths in `index.html` and `shell.js` are relative, so the site deploys cleanly at any domain root or subpath.

## Verify locally before deploying

```sh
sh tools/check-blood-ui.sh
```

This runs the Blood checks and unit tests, assembles `target/web/`, confirms `vb98.wasm` has zero imports, and exercises the site in headless Chrome (and Firefox if installed).

## Deploy

### Cloudflare (`cf` CLI)

With Cloudflare's `cf` CLI and a `cloudflare.config.ts` pointing `assets.directory` at `./target/web`:

```sh
cf deploy
```

Cloudflare picks up `target/web/_headers` automatically.

### Netlify

```sh
netlify deploy --prod --dir target/web
```

Netlify also reads `target/web/_headers` automatically.

### Other static hosts (GitHub Pages, nginx, Caddy)

Serve the contents of `target/web/` with `Content-Type: application/wasm` for `.wasm` files.
Cross-origin isolation headers (`Cross-Origin-Opener-Policy: same-origin` and `Cross-Origin-Embedder-Policy: require-corp`) give the page a finer timer, though the app also works without them.
