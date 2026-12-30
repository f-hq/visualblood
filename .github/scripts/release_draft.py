#!/usr/bin/env python3
"""Helpers for Visual Blood's draft-first immutable GitHub Release workflow.

Every release builds, smoke-tests, and uploads into a draft GitHub Release first.
Nothing public changes until every check passes and the workflow is invoked with
`publish=true`, which publishes crates.io -> npm -> finalizes the immutable GitHub Release.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
import time
from pathlib import Path

COMMIT_SHA = re.compile(r"[0-9a-f]{40}")
TAG_PATTERN = re.compile(r"v[0-9]+\.[0-9]+\.[0-9]+(-[0-9A-Za-z.-]+)?")
CHUNK_BYTES = 1 << 20
UPLOAD_ATTEMPTS = 3


class DraftError(Exception):
    """Raised when a release or draft run violates release invariants."""


def parse_pages(text: str) -> list[dict]:
    """Parse one or more JSON arrays concatenated by `gh api --paginate`."""
    decoder = json.JSONDecoder()
    items: list[dict] = []
    index = 0
    while True:
        while index < len(text) and text[index].isspace():
            index += 1
        if index == len(text):
            return items
        page, index = decoder.raw_decode(text, index)
        if not isinstance(page, list):
            raise DraftError("gh api --paginate returned a non-array page")
        items.extend(page)


def pick_release(
    releases: list[dict], tag: str, *, allow_published: bool = False
) -> tuple[int, bool, str]:
    """Return `(release_id, is_draft, target_commitish)` for the unique release carrying `tag`."""
    if not TAG_PATTERN.fullmatch(tag):
        raise DraftError(f"release tag must look like v1.2.3 (got {tag!r})")
    matching = [rel for rel in releases if rel.get("tag_name") == tag]
    if len(matching) != 1:
        raise DraftError(
            f"expected exactly 1 release with tag {tag}, found {len(matching)}; "
            f"create one with: gh release create {tag} --draft --target <40-char-sha>"
        )
    rel = matching[0]
    is_draft = rel.get("draft") is True
    if not is_draft and not allow_published:
        raise DraftError(
            f"release {tag} is already published and immutable; "
            "pass publish=true only to finish an unpublished registry"
        )
    target = str(rel.get("target_commitish", ""))
    if is_draft and not COMMIT_SHA.fullmatch(target):
        raise DraftError(
            f"draft release {tag} targets {target!r}; set a full 40-char commit SHA with: "
            f"gh release edit {tag} --target <40-char-sha>"
        )
    return int(rel["id"]), is_draft, target


def release_state(release: dict) -> str:
    """Return `'draft'` or `'published'`."""
    return "draft" if release.get("draft") is True else "published"


def local_digests(folders: list[Path]) -> dict[str, str]:
    """Map every regular file name across `folders` to its lowercase SHA-256 hex digest."""
    digests: dict[str, str] = {}
    for folder in folders:
        if not folder.is_dir():
            raise DraftError(f"asset folder does not exist: {folder}")
        for path in sorted(folder.iterdir()):
            if not path.is_file():
                continue
            if path.name in digests:
                raise DraftError(f"duplicate built asset name across folders: {path.name}")
            h = hashlib.sha256()
            with path.open("rb") as handle:
                while chunk := handle.read(CHUNK_BYTES):
                    h.update(chunk)
            digests[path.name] = h.hexdigest()
    if not digests:
        raise DraftError("no built asset files found to verify")
    return digests


def extra_assets(assets: list[dict], expected_names: set[str]) -> list[tuple[int, str]]:
    """Return `(asset_id, name)` for every remote asset not in `expected_names`."""
    extras: list[tuple[int, str]] = []
    for asset in assets:
        name = str(asset.get("name", ""))
        if name not in expected_names:
            extras.append((int(asset["id"]), name))
    return extras


def asset_problems(
    assets: list[dict], local: dict[str, str], remote_digests: dict[str, str]
) -> list[str]:
    """Return every discrepancy between `assets` (with `remote_digests`) and `local`."""
    problems: list[str] = []
    by_name: dict[str, dict] = {}
    for asset in assets:
        name = str(asset.get("name", ""))
        if name in by_name:
            problems.append(f"duplicate remote asset: {name}")
            continue
        by_name[name] = asset

    for name in sorted(set(local) - set(by_name)):
        problems.append(f"missing remote asset: {name}")
    for name in sorted(set(by_name) - set(local)):
        problems.append(f"unexpected remote asset: {name}")

    for name in sorted(set(local) & set(by_name)):
        state = by_name[name].get("state")
        if state != "uploaded":
            problems.append(f"asset {name} has state {state!r}, expected 'uploaded'")
            continue
        remote_sha = remote_digests.get(name)
        if remote_sha != local[name]:
            problems.append(
                f"digest mismatch for {name}: local={local[name]} remote={remote_sha}"
            )
    return problems


def validate_draft_run(run: dict, expected_commit: str) -> None:
    """Validate that a GitHub Actions workflow run is a green release.yml run on `expected_commit`."""
    if run.get("path") != ".github/workflows/release.yml":
        raise DraftError(
            f"draft_run_id {run.get('id')} is workflow {run.get('path')!r}, not .github/workflows/release.yml"
        )
    if run.get("status") != "completed" or run.get("conclusion") != "success":
        raise DraftError(
            f"draft_run_id {run.get('id')} is {run.get('status')}/{run.get('conclusion')}, expected completed/success"
        )
    if run.get("head_sha") != expected_commit:
        raise DraftError(
            f"draft_run_id {run.get('id')} built {run.get('head_sha')}, expected {expected_commit}"
        )


def gh_json(path: str) -> dict:
    command = ["gh", "api", "-H", "Accept: application/vnd.github+json", path]
    output = subprocess.run(command, check=True, stdout=subprocess.PIPE, text=True).stdout
    value = json.loads(output)
    if not isinstance(value, dict):
        raise DraftError(f"gh api {path} did not return a JSON object")
    return value


def gh_pages(path: str) -> list[dict]:
    command = ["gh", "api", "-H", "Accept: application/vnd.github+json", "--paginate", path]
    output = subprocess.run(command, check=True, stdout=subprocess.PIPE, text=True).stdout
    return parse_pages(output)


def read_release(repo: str, release_id: int) -> dict:
    return gh_json(f"repos/{repo}/releases/{release_id}")


def downloaded_digest(repo: str, asset_id: int) -> str:
    """Download a release asset (works on drafts too) and return its SHA-256 hex digest."""
    command = [
        "gh",
        "api",
        "-H",
        "Accept: application/octet-stream",
        f"repos/{repo}/releases/assets/{asset_id}",
    ]
    digest = hashlib.sha256()
    with subprocess.Popen(command, stdout=subprocess.PIPE) as proc:
        if proc.stdout is None:
            raise DraftError(f"could not read download stream for asset {asset_id}")
        while chunk := proc.stdout.read(CHUNK_BYTES):
            digest.update(chunk)
    if proc.returncode != 0:
        raise DraftError(f"could not download asset {asset_id}")
    return digest.hexdigest()


def cmd_find(args: argparse.Namespace) -> None:
    releases = gh_pages(f"repos/{args.repo}/releases?per_page=100")
    release_id, is_draft, target = pick_release(
        releases, args.tag, allow_published=args.allow_published
    )
    if is_draft:
        commit = target
    else:
        commit = str(gh_json(f"repos/{args.repo}/commits/{args.tag}").get("sha", ""))
        if not COMMIT_SHA.fullmatch(commit):
            raise DraftError(f"could not resolve commit SHA for published tag {args.tag}")
    print(f"release_id={release_id}")
    print(f"is_draft={'true' if is_draft else 'false'}")
    print(f"commit={commit}")


def cmd_state(args: argparse.Namespace) -> None:
    print(release_state(read_release(args.repo, args.release_id)))


def cmd_verify_draft_run(args: argparse.Namespace) -> None:
    run = gh_json(f"repos/{args.repo}/actions/runs/{args.run_id}")
    validate_draft_run(run, args.commit)
    print(f"Verified draft_run_id {args.run_id} (success on {args.commit}).")


def cmd_upload(args: argparse.Namespace) -> None:
    rel = read_release(args.repo, args.release_id)
    if release_state(rel) != "draft":
        raise DraftError(f"release {args.release_id} is no longer a draft")

    folder = Path(args.folder)
    files = sorted(p for p in folder.iterdir() if p.is_file())
    if not files:
        raise DraftError(f"no files to upload in {folder}")

    expected_names = {p.name for p in files}
    assets = gh_pages(f"repos/{args.repo}/releases/{args.release_id}/assets?per_page=100")
    for asset_id, name in extra_assets(assets, expected_names):
        print(f"Removing stale draft asset {name} (id={asset_id})", file=sys.stderr)
        subprocess.run(
            [
                "gh",
                "api",
                "-X",
                "DELETE",
                "-H",
                "Accept: application/vnd.github+json",
                f"repos/{args.repo}/releases/assets/{asset_id}",
            ],
            check=True,
        )

    cmd = [
        "gh",
        "release",
        "upload",
        args.tag,
        *[str(p) for p in files],
        "-R",
        args.repo,
        "--clobber",
    ]
    for attempt in range(1, UPLOAD_ATTEMPTS + 1):
        result = subprocess.run(cmd)
        if result.returncode == 0:
            print(f"Uploaded {len(files)} assets to draft release {args.tag}.")
            return
        if attempt == UPLOAD_ATTEMPTS:
            raise DraftError(
                f"gh release upload failed after {UPLOAD_ATTEMPTS} attempts (rc={result.returncode})"
            )
        delay = attempt * 10
        print(f"Upload attempt {attempt} failed; retrying in {delay}s...", file=sys.stderr)
        time.sleep(delay)


def cmd_check_assets(args: argparse.Namespace) -> None:
    rel = read_release(args.repo, args.release_id)
    state = release_state(rel)
    if state != "draft" and not args.allow_published:
        raise DraftError(f"release {args.release_id} is no longer a draft")
    local = local_digests([Path(folder) for folder in args.folders])
    assets = gh_pages(f"repos/{args.repo}/releases/{args.release_id}/assets?per_page=100")
    remote_digests = {
        str(asset["name"]): downloaded_digest(args.repo, int(asset["id"]))
        for asset in assets
        if asset.get("name") in local and asset.get("state") == "uploaded"
    }
    problems = asset_problems(assets, local, remote_digests)
    if problems:
        details = "\n  ".join(problems)
        raise DraftError(f"release assets do not match built files:\n  {details}")
    print(f"Verified all {len(local)} assets on {state} release {args.release_id} byte-for-byte.")


def cmd_verify_published(args: argparse.Namespace) -> None:
    rel = read_release(args.repo, args.release_id)
    if release_state(rel) != "published" or rel.get("tag_name") != args.tag:
        raise DraftError(f"release {args.release_id} is not published under {args.tag}")
    if rel.get("immutable") is not True:
        raise DraftError(
            f"expected immutable=true on published release {args.tag}, got {rel.get('immutable')!r}"
        )
    tagged = gh_json(f"repos/{args.repo}/commits/{args.tag}")
    if tagged.get("sha") != args.commit:
        raise DraftError(
            f"tag {args.tag} points to {tagged.get('sha')}, expected {args.commit}"
        )
    latest = gh_json(f"repos/{args.repo}/releases/latest")
    if latest.get("id") != args.release_id:
        raise DraftError(f"release {args.tag} is published but is not the latest release")
    assets = gh_pages(f"repos/{args.repo}/releases/{args.release_id}/assets?per_page=100")
    if args.expected_count is not None and len(assets) != args.expected_count:
        raise DraftError(
            f"published release {args.tag} has {len(assets)} assets, expected {args.expected_count}"
        )
    print(
        f"Verified immutable release {args.tag} at {args.commit} "
        f"(latest, {len(assets)} assets)."
    )


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)

    p_find = sub.add_parser("find")
    p_find.add_argument("--repo", required=True)
    p_find.add_argument("--tag", required=True)
    p_find.add_argument("--allow-published", action="store_true")
    p_find.set_defaults(run=cmd_find)

    p_state = sub.add_parser("state")
    p_state.add_argument("--repo", required=True)
    p_state.add_argument("--release-id", required=True, type=int)
    p_state.set_defaults(run=cmd_state)

    p_run = sub.add_parser("verify-draft-run")
    p_run.add_argument("--repo", required=True)
    p_run.add_argument("--run-id", required=True)
    p_run.add_argument("--commit", required=True)
    p_run.set_defaults(run=cmd_verify_draft_run)

    p_upload = sub.add_parser("upload")
    p_upload.add_argument("--repo", required=True)
    p_upload.add_argument("--release-id", required=True, type=int)
    p_upload.add_argument("--tag", required=True)
    p_upload.add_argument("folder")
    p_upload.set_defaults(run=cmd_upload)

    p_check = sub.add_parser("check-assets")
    p_check.add_argument("--repo", required=True)
    p_check.add_argument("--release-id", required=True, type=int)
    p_check.add_argument("--allow-published", action="store_true")
    p_check.add_argument("folders", nargs="+")
    p_check.set_defaults(run=cmd_check_assets)

    p_pub = sub.add_parser("verify-published")
    p_pub.add_argument("--repo", required=True)
    p_pub.add_argument("--release-id", required=True, type=int)
    p_pub.add_argument("--tag", required=True)
    p_pub.add_argument("--commit", required=True)
    p_pub.add_argument("--expected-count", type=int, default=None)
    p_pub.set_defaults(run=cmd_verify_published)

    args = parser.parse_args(argv)
    try:
        args.run(args)
    except DraftError as error:
        print(f"error: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
