#!/usr/bin/env python3
"""Tests of the limits in check_vb98_windows.py with made-up measurements. No machine is used."""

from __future__ import annotations

import copy
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parent))

import check_vb98_windows as vb98  # noqa: E402

GOOD = {"logo": [204000, 42599, 25417, 0, 378], "dungeon": [580160, 9000, 40000, 0, 16], "spine": [6720, 800, 900, 0, 200], "menu-icon": [2496, 0, 300, 1282, 66]}


def scene(name: str, strokes: int = 210, quads: int = 162, p99: int = 1060) -> dict:
    text = f"  last frame: {quads} quads, 113 text runs, {strokes} strokes, 29 images, viewport 1280x800@2x\n  GPU submit: n=19 min=122 us p50=149 us p99={p99} us max=1060 us\n"
    kinds = {region: next(kind for kind in GOOD if region.startswith(kind)) for region in vb98.REGIONS[name]}
    return {"ended": True, "exit": 0, "text": text, "errors": "", "regions": {region: list(GOOD[kind]) for region, kind in kinds.items()}}


def problems(name: str, value: dict) -> list[str]:
    return vb98.scene_problems(name, value)[1]


class SceneTests(unittest.TestCase):
    def test_a_good_scene_has_no_problem(self) -> None:
        for name in vb98.REGIONS:
            self.assertEqual(problems(name, scene(name)), [])

    def test_each_limit(self) -> None:
        for change in ({"strokes": 600}, {"quads": 4096}, {"p99": 20_000}):
            self.assertEqual(len(problems("menu", scene("menu", **change))), 1, change)

    def test_an_empty_place_is_found(self) -> None:
        for name, region, pixels in (
            ("welcome", "logo", [204000, 100, 25417, 0, 378]),
            ("welcome", "dungeon", [580160, 0, 0, 0, 1]),
            ("menu", "spine-top", [6720, 0, 900, 0, 200]),
            ("menu", "menu-icon-3", [2496, 0, 0, 2496, 1]),
        ):
            broken = scene(name)
            broken["regions"][region] = pixels
            self.assertEqual(len(problems(name, broken)), 1, region)

    def test_no_picture_and_no_counts_fail(self) -> None:
        empty = scene("menu")
        empty["regions"] = {}
        self.assertEqual(len(problems("menu", empty)), len(vb98.MENU))
        for change in ({"exit": 2}, {"ended": False}, {"text": ""}):
            self.assertEqual(len(problems("menu", {**scene("menu"), **change})), 1, change)


class DesktopTests(unittest.TestCase):
    REPORT = {"failure": "", "exit": 0, "watch": {"looks": 900, "worst_ms": 130.0, "hang": ""}, "held": {"pictures": 40, "longest_pause_ms": 60, "share_changed": 0.4, "share_after_release": 0.02}, "live_pictures": 30}

    def test_a_good_window_has_no_problem(self) -> None:
        self.assertEqual(vb98.desktop_problems(self.REPORT), [])
        self.assertEqual(vb98.desktop_problems({**self.REPORT, "held": None}), [])

    def test_a_hang_and_a_stuttering_walk_are_found(self) -> None:
        for path, value in (
            (("watch", "hang"), "no answer for 501 ms"), (("watch", "looks"), 3), (("watch", "worst_ms"), 700.0),
            (("exit",), 1), (("failure",), "'Start' did not appear"),
            (("held", "longest_pause_ms"), 330), (("held", "pictures"), 0), (("held", "share_after_release"), 0.4), (("live_pictures",), 12),
        ):
            broken = copy.deepcopy(self.REPORT)
            place = broken
            for key in path[:-1]:
                place = place[key]
            place[path[-1]] = value
            self.assertEqual(len(vb98.desktop_problems(broken)), 1, path)


if __name__ == "__main__":
    unittest.main()
