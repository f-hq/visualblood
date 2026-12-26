#!/bin/sh
# Build target/vb98.wasm and collect Blood's browser host in target/vb98-host.
#
# Usage: apps/vb98/build.sh [--workspace-only]
#
# vb98 needs the engine as a workspace member. The root workspace leaves vb98 out, because its ui
# package needs desktop libraries. So this makes a second workspace in target, with a copy of both.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/../.." && pwd)"
SPACE="$REPO_ROOT/target/vb98-workspace"
HOST="$REPO_ROOT/target/vb98-host"

mkdir -p "$SPACE/apps/vb98" "$SPACE/pkg/engine" "$SPACE/pkg/runtime" "$HOST"
for package in apps/vb98 pkg/engine pkg/runtime; do
    # A source file that no longer exists must not stay in the copy.
    rm -f "$SPACE/$package"/*.blood
    cp "$REPO_ROOT/$package"/*.blood "$SPACE/$package/"
done
cp "$REPO_ROOT/apps/vb98/package.lock" "$SPACE/package.lock"
cat > "$SPACE/workspace.blood" <<'WORKSPACE'
Workspace {
    toolchain: "0.0.23"
    members: ["apps/vb98", "pkg/engine", "pkg/runtime"]
}
WORKSPACE
[ "${1:-}" != "--workspace-only" ] || exit 0

python3 "$REPO_ROOT/apps/vb98/sync_sources.py" --check
cd "$SPACE"
blood build apps/vb98 --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o "$REPO_ROOT/target/vb98.wasm"

# The files in the cache are read-only, hence -f here and in serve.sh.
# The build has put the pinned packages into Blood's cache, each in a folder named after its hash.
HASH="$(sed -n '/name: "ui.web"/,/hash:/s/.*hash: "blake3:\([0-9a-f]*\)".*/\1/p' package.lock)"
PACKAGE=""
for base in "${BLOOD_CACHE_DIR:-}" "${XDG_CACHE_HOME:-$HOME/.cache}/blood" "/tmp/blood-cache-$(id -u)"; do
    [ -n "$base" ] || continue
    if [ -f "$base/v1/pkgs/$HASH/js/host.js" ]; then
        PACKAGE="$base/v1/pkgs/$HASH/js"
        break
    fi
done
[ -n "$HASH" ] && [ -n "$PACKAGE" ] && [ -f "$PACKAGE/host.js" ] || { echo "Blood's cache has no ui.web package $HASH" >&2; exit 1; }
for name in abi editor host render trap window; do
    cp -f "$PACKAGE/$name.js" "$HOST/$name.js"
done

# One line is added to the copies: the page needs the exports of the module, and the number of its
# window, for the wallpaper and the dungeon. A release of Blood without this place must stop the build.
chmod u+w "$HOST/window.js"
python3 - "$HOST/window.js" <<'PATCH'
import pathlib, sys

path = pathlib.Path(sys.argv[1])
text = path.read_text(encoding="utf-8")
place = "    get dead() { return dead },\n"
if text.count(place) != 1:
    sys.exit("window.js of Blood's ui.web has changed: there is no single place for the exports")
path.write_text(text.replace(place, f"{place}    exports: e, handle,\n"), encoding="utf-8")
PATCH
