#!/bin/sh
# Check the first release candidate: the limits of access, the tracked files, the licenses, the
# commands of docs/COMPATIBILITY.md in a fresh clone, and then every other check.
#
# It checks the committed state and publishes nothing. A release needs a decision of its own.
set -eu

export PATH="$HOME/.blood/bin:$HOME/.local/bin:$HOME/.cargo/bin:$PATH"
REPO_ROOT="$(CDPATH= cd -- "$(dirname -- "$0")/.." && pwd)"
cd "$REPO_ROOT"

fail() {
    echo "check-rc1: $*" >&2
    exit 1
}

[ -z "$(git status --porcelain)" ] || fail "commit the changes first"
git diff --check "$(git hash-object -t tree /dev/null)" HEAD -- '*.blood' '*.c' '*.h' '*.md' '*.mjs' '*.js' '*.ps1' '*.py' '*.rs' '*.sh' \
    || fail "there are white space errors"

echo "== Limits of access"
for package in pkg/codegen pkg/engine pkg/host pkg/office formats/ovba formats/vbp bindings/c bindings/wasm apps/vb98; do
    for field in caps test_caps; do
        # The field of the package itself stands four spaces in. A dependency has its own.
        [ "$(grep -E "^    $field:" "$package/package.blood")" = "    $field: []" ] || fail "$package: $field is not []"
    done
done
echo "9 packages declare no capability"

echo "== Tracked files"
binaries="$(git ls-files --eol | awk '$1 == "i/-text"')"
[ -z "$binaries" ] || fail "binary files are tracked: $binaries"
built="$(git ls-files '*.wasm' '*.exe' '*.dll' '*.so' '*.dylib' '*.a' '*.o' '*.lib' '*.xlsm' '*.docm')"
[ -z "$built" ] || fail "built files are tracked: $built"
# The list of private words is itself the only file that may have them.
words="$(grep -E '^[a-z]+$' public-sync/denylist.txt | paste -s -d '|' -)"
[ -n "$words" ] || fail "public-sync/denylist.txt has no machine names"
leaks="$(git grep -lIiE "$words|/home/[a-z0-9]+/|/Users/[a-z0-9]+/|[a-z]:\\\\+Users\\\\+[a-z0-9]" -- . ':!public-sync/denylist.txt' || true)"
[ -z "$leaks" ] || fail "names of a machine or a user are in: $leaks"
echo "No built files, and no names of machines or users"

echo "== Licenses and compatibility page"
for page in LICENSE THIRD_PARTY_LICENSES.md docs/COMPATIBILITY.md; do
    test -s "$page" || fail "$page is missing or empty"
done
python3 tools/check_licenses.py

echo "== Documented commands in a fresh clone"
CLONE="$(mktemp -d "${TMPDIR:-/tmp}/vb-rc1.XXXXXX")"
trap 'rm -rf "$CLONE"' EXIT
git clone -q --no-local . "$CLONE/visualblood"
(
    cd "$CLONE/visualblood"
    blood pkg fetch
    mkdir -p target
    blood build cli.main -o target/vb
)
python3 tools/check_examples.py "$CLONE/visualblood"

echo "== Every check"
make check-all
make public-check
[ -z "$(git status --porcelain)" ] || fail "the checks changed tracked files"
echo "Release candidate check: PASS at $(git rev-parse --short HEAD). Nothing was published."
