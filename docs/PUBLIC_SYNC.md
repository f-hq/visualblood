# Development and public exports

## TL;DR

Develop on this repository's main branch. Run `make public-stage` to build a local public preview from approved files.
The preview has its own Git history and no remote. Publishing requires a separate decision and a clean destination.

## Repository roles

All development belongs in `osolmaz/visualblood-private`. It holds the implementation plan, reference tests and release tooling.
Keep machine details, raw captures and account information out of both histories.

The original `osolmaz/visualblood` repository is private and already contains the development history.
Keep it private. Deleting the planning files in a later commit would leave those files readable in its history.
Do not push a preview there, change its visibility or use it as a parent for public commits.
Before the first publication, agree on a fresh destination. To reuse the name, first move the old repository to a private archive name with the owner's approval and verify the archive remains private.
Use a clean repository with no imported refs or prior workflow logs. Never force-push a replacement history or mirror development refs.

## Selection and review

The export uses the same separation of source and public documentation as F-Office.
[The manifest](../public-sync/manifest.json) maps each public destination to one tracked source path.
Each mapping either copies a file unchanged or takes its replacement from `public-overlay/`.
Only listed regular files qualify. The first approved set contains the license and two example modules, plus the public README.
New source files stay private until their paths are explicitly added. Add an interpreter package and its public build instructions together when both are ready to ship.

1. Review the complete file content before listing it. Pick an identical relative path for a shared file or put its public version under `public-overlay/`. The public version replaces the entire file.
2. For a commit that changes exportable content, supply a separate Conventional Commit subject in a `Public-Subject` trailer. Keep private references and development details out of this line. The initial export has a fixed public subject.
3. Keep a reviewed author name in [the author list](../public-sync/authors.json) and use a GitHub no-reply address. The exporter preserves the human author's name and timestamp. Check the public identity before approval.
4. Run `make check` before committing. Run `make public-check` from a clean full checkout after committing. Both checks run in CI. A private-only change needs no public subject.
5. Run `make public-stage` for a fresh preview. Inspect the complete log, including every intermediate diff. Search for private details beyond the literal [denylist](../public-sync/denylist.txt), inspect the examples and check public links. Check the release build from the preview once it has executable code.

A change that affects the public examples can use this form.

```sh
git commit -m "docs: explain the scalar example [skip ci]" \
  -m "Public-Subject: docs: explain the scalar example"
make public-check
make public-stage
```

The staging command prints a directory under `target/`. From that directory run the following checks.

```sh
git remote -v
git log --reverse --format=fuller -p
git ls-tree -r --name-only HEAD
git fsck --full
```

Expect no remotes. Never copy the development repository's Git directory, tags, branch history or object database into a public project.
The preview contains only newly written Git objects. An identical approved file can have the same blob ID in both repositories.

## Replay and failure behavior

The local tool requires Git 2.28 or later and Ruby 2.7 or later. It reads committed blobs without starting Office.
The first commit that adds the manifest sets the initial snapshot. Each later first-parent commit contributes one public commit if its selected files change.
Private subjects and bodies never become public commit messages. A missing or rejected public subject stops the export.
A mapping must exist at the historical revision and still be approved at the current tip. Adding a file today cannot expose its earlier private revisions.
Every selected revision passes the current content checks, even if the next commit removes the offending text.
Symlinks, path traversal, binary data and unapproved identities block the preview. These checks cannot identify every possible disclosure. Review every diff.

The staging tool only exports locally. It has no command to publish, change visibility, accept outside changes or update a remote.
After the first authorized release, record the approved private revision and public head in a private release record.
Require the next preview to contain that public head as an ancestor and the remote branch to match the reviewed base.
If the manifest changed prior history or a public contributor changed the branch, stop and review the difference. Preserve contributor attribution when integrating public work.
Never accept a diverged history automatically. Add publication and inbound synchronization only with a confirmed destination and a tested review process.
