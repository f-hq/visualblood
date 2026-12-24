#!/usr/bin/env python3
"""Check vb98.exe on a Windows machine. Use tools/check-vb98-windows.sh, which builds it first.

    VB_REF_HOST=<ssh-alias> tools/check_vb98_windows.py FOLDER [--interactive]

FOLDER is the build under visualblood-ref on that machine, such as src/vb98-0123456789abcdef.

The first stage draws scenes on the graphics card without a window. Direct3D takes 4096 strokes and
4096 quads for a frame and drops the rest, so the counts have a limit, and the pictures must have the
logo, the name on the Start menu and all icons in their places. --interactive also opens the real
window on the desktop there, presses its buttons, and fails when it does not answer for 500 ms.
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import re
import shlex
import sys
from typing import Any

TOOLS = Path(__file__).resolve().parent
sys.path.insert(0, str(TOOLS / "bench"))

from run_windows_r02 import POWERSHELL, Host  # noqa: E402

HARD_LIMIT = 4096
# The most that a scene may use. The first is the desk at the start: the dungeon and the Welcome window.
STROKES = {"welcome": 600, "menu": 600, "everything": 2000}
SUBMIT_P99_US = 8000
LONGEST_ANSWER_MS = 500
# A held key moves the dungeon each 33 ms. The old build paused for 300 ms and more.
LONGEST_PAUSE_MS = 200
# Pictures in a second of the dungeon behind the Welcome window. It aims at 30, and some look the same.
LIVE_PICTURES = 18

# Places in a window of 1280 by 800 points: left, top, width, height.
LOGO = (530, 219, 600, 85)
# The part of the dungeon that the Welcome window leaves free, with the health in its status strip.
DUNGEON = (118, 92, 370, 392)
SPINE = {"spine-top": (8, 590, 28, 60), "spine-middle": (8, 650, 28, 60), "spine-bottom": (8, 710, 28, 55)}
MENU_ROWS = (386, 428, 461, 494, 535, 568, 601, 634, 667, 741)
MENU = {**SPINE, **{f"menu-icon-{i}": (44, y, 26, 24) for i, y in enumerate(MENU_ROWS)}}
REGIONS: dict[str, dict[str, tuple[int, int, int, int]]] = {"welcome": {"logo": LOGO, "dungeon": DUNGEON}, "menu": MENU, "everything": MENU}


def region_problem(name: str, counts: list[int]) -> str:
    """Why a part of a picture is not as it should be, or nothing."""
    total, white, red, face, colours = counts
    if name == "logo" and (white < total * 0.12 or red < total * 0.07):
        return f"the logo is not complete: {white} light and {red} red pixels of {total}"
    if name == "dungeon" and (colours < 12 or face > 0 or red < total * 0.02):
        return f"the dungeon is not there: {colours} colours, {red} red pixels and {face} of a window, of {total}"
    if name.startswith("spine") and white < total * 0.05:
        return f"the name on the Start menu is not complete: {white} white pixels of {total} in {name}"
    if name.startswith("menu-icon") and (face > total * 0.75 or colours < 3):
        return f"{name} is empty: {face} of {total} pixels have the colour of the menu"
    return ""


def scene_problems(name: str, scene: dict[str, Any]) -> tuple[str, list[str]]:
    """One line about a scene, and what is wrong with it."""
    if not scene["ended"] or scene["exit"] != 0:
        return "did not draw", [f"{name}: exit code {scene['exit']}: {scene['errors']}"]
    counts = re.search(r"last frame: (\d+) quads, \d+ text runs, (\d+) strokes, (\d+) images", scene["text"])
    submit = re.search(r"GPU submit: n=(\d+) .*p99=(\d+) us", scene["text"])
    if not counts or not submit:
        return "no counts", [f"{name}: vb98.exe printed no counts"]
    quads, strokes, images = map(int, counts.groups())
    p99 = int(submit[2])
    found = []
    if strokes >= min(STROKES[name], HARD_LIMIT):
        found.append(f"{strokes} strokes, and the limit is {STROKES[name]}")
    if quads >= HARD_LIMIT:
        found.append(f"{quads} quads, and Direct3D takes {HARD_LIMIT}")
    if p99 > SUBMIT_P99_US:
        found.append(f"the slowest frames took {p99} us to submit, and the limit is {SUBMIT_P99_US}")
    for region in REGIONS[name]:
        pixels = scene["regions"].get(region)
        found += [problem] if (problem := region_problem(region, pixels) if pixels else f"no picture of {region}") else []
    line = f"{strokes} strokes, {quads} quads, {images} images, p99 submit {p99} us, {len(REGIONS[name])} places looked at"
    return line, [f"{name}: {problem}" for problem in found]


def desktop_problems(report: dict[str, Any]) -> list[str]:
    """What went wrong with the real window."""
    found = [report["failure"]] if report["failure"] else []
    watch = report.get("watch") or {"looks": 0, "worst_ms": 0, "hang": ""}
    if watch["hang"]:
        found.append(f"the window hung: {watch['hang']}")
    if watch["looks"] < 100 and not found:
        found.append(f"the watchdog looked only {watch['looks']} times")
    if watch["worst_ms"] > LONGEST_ANSWER_MS and not watch["hang"]:
        found.append(f"an answer took {watch['worst_ms']:.0f} ms")
    if not report["failure"] and report.get("exit") != 0:
        found.append(f"exit code {report.get('exit')}")
    if held := report.get("held"):
        if held["pictures"] < 10 or held["longest_pause_ms"] > LONGEST_PAUSE_MS:
            found.append(f"a held key gave {held['pictures']:.0f} pictures with a pause of {held['longest_pause_ms']:.0f} ms")
        if held["share_after_release"] > held["share_changed"] / 2:
            found.append("the dungeon turned on after the key went up")
    if (live := report.get("live_pictures")) is not None and live < LIVE_PICTURES:
        found.append(f"the dungeon in the background shows only {live:.0f} pictures in a second")
    return found


def check(host: Host, build: str, interactive: bool, pictures: Path) -> list[str]:
    name = f"vb98-check-{os.getpid()}"
    folder = shlex.quote(f"{host.base}/runs/{name}")
    windows_folder = f"{host.windows_base}\\runs\\{name}"
    found: list[str] = []

    def stage(which: str, timeout: float) -> Any:
        command = f"{POWERSHELL} -NoProfile -ExecutionPolicy Bypass -File {shlex.quote(windows_folder + chr(92) + 'vb98_windows.ps1')} -Dir {shlex.quote(windows_folder)} -Stage {which}"
        host.run(command, timeout=timeout)
        result = "desktop" if which == "interactive" else which
        return json.loads(host.run(f"cat {folder}/{result}.json").lstrip("\ufeff"))

    try:
        host.run(f"mkdir -p {folder} && cp {shlex.quote(f'{host.base}/{build}/vb98.exe')} {folder}/ && cat > {folder}/vb98_windows.ps1", data=(TOOLS / "vb98_windows.ps1").read_bytes())
        host.run(f"cat > {folder}/regions.json", data=json.dumps(REGIONS).encode())
        scenes = stage("headless", 150)
        for scene in REGIONS:
            line, problems = scene_problems(scene, scenes[scene])
            print(f"{'FAIL' if problems else 'ok  '} {scene:<11} {line}")
            found += problems
            if picture := host.fetch(f"cat {folder}/{scene}.png"):
                (pictures / f"vb98-windows-{scene}.png").write_bytes(picture)
        if interactive:
            report = stage("interactive", 300)
            problems = desktop_problems(report)
            watch = report.get("watch") or {}
            print(f"{'FAIL' if problems else 'ok  '} window      open after {report.get('window_ms')} ms, {len(report['names'])} names in UI Automation, {len(report['steps'])} steps")
            print(f"     watchdog    {watch.get('looks')} looks, the slowest answer took {watch.get('worst_ms', 0):.0f} ms")
            print(f"     background  {report.get('live_pictures', 'not watched')} pictures of the dungeon in a second")
            print(f"     held key    {report.get('held') or report.get('real_input')}")
            if stalls := (report.get("stalls") or "").strip():
                print(f"     vb98.exe says: {stalls}")
            found += [f"window: {problem}" for problem in problems]
    finally:
        host.run(f"rm -r {folder}", check=False)
    return found


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("build")
    parser.add_argument("--interactive", action="store_true")
    parser.add_argument("--pictures", type=Path, default=TOOLS.parent / "target")
    args = parser.parse_args(argv)
    alias = os.environ.get("VB_REF_HOST")
    if not alias:
        print("error: set VB_REF_HOST to the SSH alias of the Windows reference host", file=sys.stderr)
        return 2
    found = check(Host(alias), args.build, args.interactive, args.pictures)
    for problem in found:
        print(f"FAIL {problem}")
    print(f"vb98.exe check: {'FAIL' if found else 'PASS'}")
    return 1 if found else 0


if __name__ == "__main__":
    raise SystemExit(main())
