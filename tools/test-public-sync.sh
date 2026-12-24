#!/bin/sh
set -eu
tool="$PWD/tools/public-sync.rb"
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
export GIT_CONFIG_NOSYSTEM=1 GIT_CONFIG_GLOBAL=/dev/null
export GIT_AUTHOR_NAME="Test Author" GIT_AUTHOR_EMAIL="test@users.noreply.github.com"
export GIT_COMMITTER_NAME="$GIT_AUTHOR_NAME" GIT_COMMITTER_EMAIL="$GIT_AUTHOR_EMAIL"
git init -q --initial-branch=main "$tmp"
cd "$tmp"
commit_change() {
    git add -A
    git commit -qm "confidential detail" -m "Public-Subject: $1"
}
expect_block() {
    if ruby "$tool" check >"$tmp/.git/output" 2>&1; then
        echo "Unexpectedly accepted $1" >&2
        exit 1
    fi
    grep -q "$1" "$tmp/.git/output" || { cat "$tmp/.git/output" >&2; exit 1; }
}
printf 'private-file\n' > README.md
commit_change "docs: private"
mkdir public-sync public-overlay
echo 'target/' > .gitignore
echo '["Test Author"]' > public-sync/authors.json
echo '{"README.md":"public-overlay/README.md"}' > public-sync/manifest.json
echo 'confidential' > public-sync/denylist.txt
echo 'public' > public-overlay/README.md
commit_change "docs: start"
echo 'internal' > notes
git add notes
git commit -qm 'confidential'
echo 'revision' >> public-overlay/README.md
expect_block 'local changes'
commit_change "docs: revise example"
ruby "$tool" stage >/dev/null
set -- target/public-*
preview=$1
test "$(git -C "$preview" rev-list --count HEAD)" = 2
test "$(git -C "$preview" log -1 --format=%s)" = 'docs: revise example'
test "$(git -C "$preview" log -1 --format=%an)" = 'Test Author'
test "$(git -C "$preview" ls-files)" = README.md
test "$(git -C "$preview" show HEAD~1:README.md)" = public
test -z "$(git -C "$preview" remote)"
test ! -e "$preview/.git/objects/info/alternates"
cmp "$preview/README.md" public-overlay/README.md
if git -C "$preview" cat-file -e "$(git rev-parse HEAD)" 2>/dev/null; then
    echo 'Private commit reachable' >&2
    exit 1
fi
ruby "$tool" stage >/dev/null
set -- target/public-*
test "$(git -C "$1" rev-parse HEAD)" = "$(git -C "$2" rev-parse HEAD)"
git checkout -qb denied
echo 'Confidential' >> public-overlay/README.md
commit_change 'docs: change example'
echo 'removed' > public-overlay/README.md
commit_change 'docs: remove text'
expect_block 'denied text'
git checkout -q main
git checkout -qb symlink
git rm -q public-overlay/README.md
mkdir -p public-overlay
ln -s ../notes public-overlay/README.md
commit_change 'docs: add link'
expect_block 'non-regular'
git checkout -q main
git checkout -qb traversal
echo '{"../outside":"../outside"}' > public-sync/manifest.json
commit_change 'docs: new path'
expect_block 'invalid path'
git checkout -q main
git checkout -qb message
echo 'body' >> public-overlay/README.md
git commit -qam 'confidential'
expect_block 'Public-Subject'
git checkout -q main
echo 'new' >> public-overlay/README.md
commit_change 'docs: confidential information'
expect_block 'denied text'
echo 'Public export history and rejection tests passed.'
