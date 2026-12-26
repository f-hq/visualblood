#!/bin/sh
# Build the vb program and the WebAssembly module twice from nothing and compare the bytes.
#
# The two builds share the sources and the installed tools. They differ in the folder, the
# compiler's cache, its store, the output path and the time zone.
#
# Each build gets an empty store with --db. Without it Blood keeps a store in .blood, which
# remembers older versions of the source. The order of functions in the output depends on it, so
# two checkouts with the same source and another history give other bytes.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
CACHE=""
for base in "${BLOOD_CACHE_DIR:-}" "${XDG_CACHE_HOME:-$HOME/.cache}/blood" "/tmp/blood-cache-$(id -u)"; do
    [ -n "$base" ] || continue
    if [ -d "$base/v1/pkgs" ]; then
        CACHE="$base"
        break
    fi
done
cd "$REPO_ROOT"

for tool in blood clang wasm-ld git tar python3; do
    command -v "$tool" >/dev/null 2>&1 || { echo "Missing '$tool'" >&2; exit 1; }
done

TMP="$(mktemp -d "${TMPDIR:-/tmp}/vb-reproducible.XXXXXX")"
trap 'rm -rf "$TMP"' EXIT

digest() {
    python3 -c 'import hashlib, sys; print(hashlib.sha256(open(sys.argv[1], "rb").read()).hexdigest())' "$1"
}

# build SOURCE_FOLDER OUTPUT_FOLDER STORE CACHE_FOLDER
build() (
    mkdir -p "$2" "$4/blood/v1"
    # The pinned packages are inputs. They are verified by the hashes in package.lock.
    cp -R "$CACHE/v1/pkgs" "$4/blood/v1/"
    export XDG_CACHE_HOME="$4"
    cd "$1"
    blood build cli.main --db "$3" -o "$2/vb" >/dev/null
    blood build bindings/wasm --db "$3" --target wasm32-unknown --emit cdylib --opt 3 --lto thin \
        -o "$2/visualblood.wasm" >/dev/null
)

blood pkg fetch >/dev/null
if [ -z "$CACHE" ]; then
    for base in "${BLOOD_CACHE_DIR:-}" "${XDG_CACHE_HOME:-$HOME/.cache}/blood" "/tmp/blood-cache-$(id -u)"; do
        [ -n "$base" ] || continue
        if [ -d "$base/v1/pkgs" ]; then
            CACHE="$base"
            break
        fi
    done
fi
[ -n "$CACHE" ] && [ -d "$CACHE/v1/pkgs" ] || { echo "Blood cache v1/pkgs not found" >&2; exit 1; }
COPY="$TMP/another/folder/with a longer name"
mkdir -p "$COPY"
git ls-files -z --cached --others --exclude-standard | tar --null -T - -cf - | tar -xf - -C "$COPY"

build "$REPO_ROOT" "$TMP/first" "$TMP/first-store" "$TMP/first-cache"
TZ=Pacific/Kiritimati build "$COPY" "$TMP/second/output" "$TMP/second-store" "$TMP/second-cache"

echo "$(blood --version | head -n 1)"
clang --version | head -n 1
wasm-ld --version
echo "Host: $(uname -sm)"
status=0
for name in vb visualblood.wasm; do
    first="$(digest "$TMP/first/$name")"
    if cmp -s "$TMP/first/$name" "$TMP/second/output/$name"; then
        echo "SAME    $first  $name"
    else
        echo "DIFFER  $first  $name"
        echo "        $(digest "$TMP/second/output/$name")  $name"
        status=1
    fi
done
[ "$status" -eq 0 ] || { echo "Reproducible build check: FAIL" >&2; exit 1; }
echo "Reproducible build check: PASS"
