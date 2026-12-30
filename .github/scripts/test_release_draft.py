#!/usr/bin/env python3
"""Unit tests for .github/scripts/release_draft.py."""

from __future__ import annotations

import hashlib
import tempfile
import unittest
from pathlib import Path

import release_draft as rd

SHA_A = "a" * 40
SHA_B = "b" * 40


class ReleaseDraftTests(unittest.TestCase):
    def test_parse_pages_concatenated(self) -> None:
        raw = '[{"id": 1}]\n[{"id": 2}, {"id": 3}]  '
        self.assertEqual(rd.parse_pages(raw), [{"id": 1}, {"id": 2}, {"id": 3}])

    def test_parse_pages_rejects_non_list(self) -> None:
        with self.assertRaises(rd.DraftError):
            rd.parse_pages('{"id": 1}')

    def test_pick_release_draft_ok(self) -> None:
        rels = [
            {"id": 10, "tag_name": "v0.4.0", "draft": False, "target_commitish": "main"},
            {"id": 11, "tag_name": "v0.5.0", "draft": True, "target_commitish": SHA_A},
        ]
        self.assertEqual(rd.pick_release(rels, "v0.5.0"), (11, True, SHA_A))

    def test_pick_release_rejects_branch_target_on_draft(self) -> None:
        rels = [{"id": 11, "tag_name": "v0.5.0", "draft": True, "target_commitish": "main"}]
        with self.assertRaises(rd.DraftError):
            rd.pick_release(rels, "v0.5.0")

    def test_pick_release_rejects_published_by_default(self) -> None:
        rels = [{"id": 11, "tag_name": "v0.5.0", "draft": False, "target_commitish": "main"}]
        with self.assertRaises(rd.DraftError):
            rd.pick_release(rels, "v0.5.0")
        self.assertEqual(
            rd.pick_release(rels, "v0.5.0", allow_published=True), (11, False, "main")
        )

    def test_pick_release_rejects_missing_or_duplicate(self) -> None:
        with self.assertRaises(rd.DraftError):
            rd.pick_release([], "v0.5.0")
        dup = [
            {"id": 1, "tag_name": "v0.5.0", "draft": True, "target_commitish": SHA_A},
            {"id": 2, "tag_name": "v0.5.0", "draft": True, "target_commitish": SHA_A},
        ]
        with self.assertRaises(rd.DraftError):
            rd.pick_release(dup, "v0.5.0")

    def test_pick_release_rejects_bad_tag(self) -> None:
        with self.assertRaises(rd.DraftError):
            rd.pick_release([], "0.5.0")

    def test_local_digests_and_duplicates(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            d1 = Path(tmp) / "a"
            d2 = Path(tmp) / "b"
            d1.mkdir()
            d2.mkdir()
            (d1 / "one.bin").write_bytes(b"hello")
            (d2 / "two.bin").write_bytes(b"world")
            got = rd.local_digests([d1, d2])
            self.assertEqual(got["one.bin"], hashlib.sha256(b"hello").hexdigest())
            self.assertEqual(got["two.bin"], hashlib.sha256(b"world").hexdigest())
            (d2 / "one.bin").write_bytes(b"dup")
            with self.assertRaises(rd.DraftError):
                rd.local_digests([d1, d2])

    def test_extra_assets_identifies_stale_files(self) -> None:
        assets = [
            {"id": 1, "name": "visualblood.wasm"},
            {"id": 2, "name": "old-stale.tar.gz"},
        ]
        self.assertEqual(
            rd.extra_assets(assets, {"visualblood.wasm", "SHA256SUMS.txt"}),
            [(2, "old-stale.tar.gz")],
        )

    def test_asset_problems_detects_all_faults(self) -> None:
        local = {"a": "111", "b": "222", "c": "333"}
        assets = [
            {"name": "a", "state": "uploaded"},
            {"name": "b", "state": "starter"},
            {"name": "extra", "state": "uploaded"},
        ]
        remote = {"a": "999"}
        problems = rd.asset_problems(assets, local, remote)
        self.assertIn("missing remote asset: c", problems)
        self.assertIn("unexpected remote asset: extra", problems)
        self.assertIn("asset b has state 'starter', expected 'uploaded'", problems)
        self.assertIn("digest mismatch for a: local=111 remote=999", problems)

    def test_asset_problems_clean(self) -> None:
        local = {"a": "111"}
        assets = [{"name": "a", "state": "uploaded"}]
        self.assertEqual(rd.asset_problems(assets, local, {"a": "111"}), [])

    def test_validate_draft_run(self) -> None:
        good = {
            "id": 99,
            "path": ".github/workflows/release.yml",
            "status": "completed",
            "conclusion": "success",
            "head_sha": SHA_A,
        }
        rd.validate_draft_run(good, SHA_A)

        with self.assertRaises(rd.DraftError):
            rd.validate_draft_run({**good, "head_sha": SHA_B}, SHA_A)
        with self.assertRaises(rd.DraftError):
            rd.validate_draft_run({**good, "conclusion": "failure"}, SHA_A)
        with self.assertRaises(rd.DraftError):
            rd.validate_draft_run({**good, "path": ".github/workflows/check.yml"}, SHA_A)


if __name__ == "__main__":
    unittest.main()
