#!/usr/bin/env python3
"""3-way Windows benchmark: Excel VBA 7.1 vs vb.exe run (VM) vs vb.exe build (Native AOT).

    VB_REF_HOST=<ssh-alias> tools/bench/run_windows_native_bench.py run
    tools/bench/run_windows_native_bench.py report tests/captures/windows-native-r02-A.json

Reuses the exact 7 R02 workloads, source staging, and statistics helpers from run_windows_r02.py.
Saves raw captures under ignored tests/captures/.
"""

from __future__ import annotations

import argparse
from datetime import datetime, timezone
import gzip
import hashlib
import json
import os
from pathlib import Path
import shlex
import subprocess
import sys
import tempfile
from typing import Any

BENCH_DIR = Path(__file__).resolve().parent
REPO_ROOT = BENCH_DIR.parents[1]
if str(BENCH_DIR) not in sys.path:
    sys.path.insert(0, str(BENCH_DIR))

import bench_runner  # noqa: E402
import run_windows_r02 as r02  # noqa: E402

POWERSHELL = r02.POWERSHELL
SESSION_TIMEOUT_SECONDS = 640


def stage_native_config(work: Path) -> dict[str, Any]:
    """Stage all R02 sources and extend the config with `vb.exe build` and native run args."""
    config = r02.stage(work)
    for w_cfg, w_spec in zip(config["workloads"], r02.WORKLOADS, strict=True):
        w_cfg["build_arguments"] = " ".join(
            ["build", *w_spec["files"], "--entry", w_spec["entry"], "--opt", "3", *r02.BUDGET]
        )
        # Native binaries receive only runtime entry args (--arg / --arg-file).
        extra = [tok for tok in w_spec["options"] if tok not in r02.BUDGET]
        w_cfg["native_arguments"] = " ".join(extra)
    return config


def run_session(alias: str) -> Path:
    host = r02.Host(alias)
    folder = r02.build_vb(host)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    run_id = f"vbnat-{stamp}-{os.getpid()}"
    remote = f"{host.base}/trusted/{run_id}"
    quoted = shlex.quote(remote)
    windows_dir = f"{host.windows_base}\\trusted\\{run_id}"
    engine_dir = f"{host.windows_base}\\{folder.replace('/', chr(92))}\\pkg\\engine"
    capture = REPO_ROOT / "tests" / "captures" / f"windows-native-r02-{stamp}.json"
    with tempfile.TemporaryDirectory(prefix="vb-nat-") as name:
        work = Path(name)
        config = stage_native_config(work)
        config["engine_dir"] = engine_dir
        host.run(f"mkdir -p {quoted}")
        try:
            host.run(f"cp {shlex.quote(f'{host.base}/{folder}/vb.exe')} {quoted}/")
            for text in ("log.txt", "source.txt"):
                host.run(f"gzip -d > {quoted}/{text}", data=gzip.compress((work / text).read_bytes(), 6), timeout=180)
            config["staged_sha256"] = {
                path.name: hashlib.sha256(path.read_bytes()).hexdigest() for path in sorted(work.iterdir())
            }
            config["staged_sha256"]["vb.exe"] = host.run(f"sha256sum {quoted}/vb.exe").split()[0]
            files = [work / f for f in config["staged_sha256"] if f not in ("log.txt", "source.txt", "vb.exe")]
            (work / "run-config.json").write_text(json.dumps(config, indent=2) + "\n", encoding="utf-8")
            files += [work / "run-config.json", BENCH_DIR / "windows_native_bench.ps1"]
            subprocess.run(["scp", "-q", "-o", "BatchMode=yes", *map(str, files), f"{alias}:{remote}/"], check=True, timeout=120)
            script = shlex.quote(f"{windows_dir}\\windows_native_bench.ps1")
            command = f"{POWERSHELL} -NoProfile -ExecutionPolicy Bypass -File {script} -RunDir {shlex.quote(windows_dir)} -Launch"
            print(host.run(command, timeout=SESSION_TIMEOUT_SECONDS).strip())
            raw = host.run(f"cat {quoted}/capture.json", timeout=120)
        finally:
            host.run(f"rm -rf {quoted}", check=False)
    capture.parent.mkdir(parents=True, exist_ok=True)
    capture.write_text(raw.lstrip("\ufeff"), encoding="utf-8")
    return capture


def summarize(capture: dict[str, Any]) -> dict[str, Any]:
    """Check every sample checksum/order and reduce to medians and paired ratios."""
    frequency = capture["timer_frequency_hz"]
    config = capture["config"]

    def positive(start: int, stop: int) -> float:
        if stop <= start:
            raise ValueError("a sample has no duration")
        return (stop - start) * 1000.0 / frequency

    def proc_ms(sample: dict[str, Any], expected: str, label: str) -> float:
        if sample["output"].strip() != expected:
            raise ValueError(f"{label} printed {sample['output']!r} instead of {expected!r}")
        return positive(sample["start"], sample["stop"])

    def excel_ms(sample: str, expected: str) -> float:
        start, stop, kind, value = sample.split("|")
        if (kind, value) != ("Long", expected):
            raise ValueError(f"Excel returned {kind} {value!r} instead of Long {expected!r}")
        return positive(int(start), int(stop))

    def ratio_stats(ref_ms: list[float], cand_ms: list[float]) -> dict[str, Any]:
        ratios = [r / c for r, c in zip(ref_ms, cand_ms, strict=True)]
        low, high = bench_runner.bootstrap_median_ci(ratios, seed=bench_runner.DEFAULT_SEED)
        band = bench_runner.equivalence_band(bench_runner.DEFAULT_THRESHOLD_PCT)
        return {
            "ratio": bench_runner.median(ratios),
            "low": low,
            "high": high,
            "verdict": bench_runner.classify_verdict(low, high, *band),
        }

    workloads: dict[str, Any] = {}
    for w in config["workloads"]:
        wid = w["id"]
        data = capture["workloads"][wid]
        expected = w["expected"]
        if len(data["pairs"]) != config["pairs"] or len(data["warmups"]) != config["warmups"]:
            raise ValueError(f"{wid}: samples are missing")
        want_orders = ["excel-vm-native" if i % 2 == 0 else "native-vm-excel" for i in range(config["pairs"])]
        if [p["order"] for p in data["pairs"]] != want_orders:
            raise ValueError(f"{wid}: pair alternation order is wrong")
        for sample in data["warmups"]:
            excel_ms(sample["excel"], expected)
            proc_ms(sample["vm"], expected, f"{wid} vm warmup")
            proc_ms(sample["native"], expected, f"{wid} native warmup")
        e_ms = [excel_ms(p["excel"], expected) for p in data["pairs"]]
        v_ms = [proc_ms(p["vm"], expected, f"{wid} vm") for p in data["pairs"]]
        n_ms = [proc_ms(p["native"], expected, f"{wid} native") for p in data["pairs"]]
        workloads[wid] = {
            "excel_ms": r02.spread(e_ms),
            "vm_ms": r02.spread(v_ms),
            "native_ms": r02.spread(n_ms),
            "vb_nothing_ms": r02.spread([proc_ms(s, "0", f"{wid} nothing") for s in data["vb_nothing"]]),
            "excel_over_vm": ratio_stats(e_ms, v_ms),
            "excel_over_native": ratio_stats(e_ms, n_ms),
            "vm_over_native": ratio_stats(v_ms, n_ms),
            "build_ms": data["build_ms"],
            "native_bytes": data["native_bytes"],
            "busy_percent": [data["background_busy_percent_before"], data["background_busy_percent_after"]],
        }

    launches = capture["launches"]
    if len(launches) != config["launches"]:
        raise ValueError("cold starts are missing")
    for item in launches:
        if item["excel"]["output"] != "main-returned":
            raise ValueError("Excel did not finish hello.bas")
    mib = 1024 * 1024
    le = [positive(item["excel"]["start"], item["excel"]["stop"]) for item in launches]
    lv = [proc_ms(item["vm"], "Hello, Visual Blood", "hello vm") for item in launches]
    ln = [proc_ms(item["native"], "Hello, Visual Blood", "hello native") for item in launches]
    launch = {
        "excel_ms": r02.spread(le),
        "vm_ms": r02.spread(lv),
        "native_ms": r02.spread(ln),
        "excel_over_vm": ratio_stats(le, lv),
        "excel_over_native": ratio_stats(le, ln),
        "excel_peak_mib": r02.spread([item["excel"]["peak_working_set_bytes"] / mib for item in launches]),
        "vm_peak_mib": r02.spread([item["vm"]["peak_working_set_bytes"] / mib for item in launches]),
        "native_peak_mib": r02.spread([item["native"]["peak_working_set_bytes"] / mib for item in launches]),
    }
    return {"workloads": workloads, "launch": launch}


def render(capture: dict[str, Any]) -> str:
    summary = summarize(capture)

    def ms(stats: dict[str, float]) -> str:
        return f"{stats['median']:.1f} ms ({stats['q1']:.1f}-{stats['q3']:.1f})"

    def rat(r: dict[str, Any]) -> str:
        return f"{r['ratio']:.2f} ({r['low']:.2f}-{r['high']:.2f})"

    lines = [
        "| Workload | Excel VBA | `vb.exe run` (VM) | Native `.exe` | Excel / VM | Excel / Native | VM / Native | Build | Size |",
        "|---|---:|---:|---:|---:|---:|---:|---:|---:|",
    ]
    for wid, label in r02.FAMILIAR.items():
        r = summary["workloads"][wid]
        kb = r["native_bytes"] / 1024.0
        lines.append(
            f"| {label} | {ms(r['excel_ms'])} | {ms(r['vm_ms'])} | {ms(r['native_ms'])} | "
            f"{rat(r['excel_over_vm'])} | {rat(r['excel_over_native'])} | {rat(r['vm_over_native'])} | "
            f"{r['build_ms'] / 1000.0:.2f} s | {kb:.0f} KB |"
        )
    ln = summary["launch"]
    busy = [v for r in summary["workloads"].values() for v in r["busy_percent"]]
    lines += [
        "",
        "| Cold start (`hello.bas`) | Excel | `vb.exe run` | Native `hello.exe` | Excel / Native | Peak RAM (XL / VM / Nat) |",
        "|---|---:|---:|---:|---:|---:|",
        f"| New process | {ms(ln['excel_ms'])} | {ms(ln['vm_ms'])} | {ms(ln['native_ms'])} | "
        f"{rat(ln['excel_over_native'])} | {ln['excel_peak_mib']['median']:.1f} / {ln['vm_peak_mib']['median']:.1f} / {ln['native_peak_mib']['median']:.1f} MiB |",
        "",
        f"Captured: {capture['captured_at_utc']} | Background CPU: {min(busy):.1f}% to {max(busy):.1f}% | "
        f"vb.exe: {capture['vb_program_bytes']} bytes | hello.exe: {capture['hello_native']['bytes']} bytes ({capture['hello_native']['build_ms'] / 1000.0:.2f} s)",
    ]
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("run")
    rep = commands.add_parser("report")
    rep.add_argument("capture", type=Path)
    args = parser.parse_args(argv)
    try:
        if args.command == "run":
            alias = os.environ.get("VB_REF_HOST")
            if not alias:
                raise RuntimeError("set VB_REF_HOST")
            path = run_session(alias)
            print(render(json.loads(path.read_text(encoding="utf-8"))))
            print(f"\nSaved: {path.relative_to(REPO_ROOT)}")
        else:
            print(render(json.loads(args.capture.read_text(encoding="utf-8"))))
    except (OSError, RuntimeError, ValueError, KeyError, subprocess.SubprocessError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
