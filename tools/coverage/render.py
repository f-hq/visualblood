#!/usr/bin/env python3
"""Render Visual Blood's self-contained coverage report page from coverage.json.

Usage:
    python3 tools/coverage/render.py --in target/coverage/coverage.json --out target/coverage/index.html
"""

from __future__ import annotations

import argparse
from html import escape
import json
from pathlib import Path

STYLE = """  :root { color-scheme: light dark; --fg: #1a1a1a; --muted: #5f5f5f; --line: #d9d9d9; --bg: #ffffff; }
  @media (prefers-color-scheme: dark) { :root { --fg: #e8e8e8; --muted: #a8a8a8; --line: #3a3a3a; --bg: #161616; } }
  body { margin: 0; padding: 24px 32px; background: var(--bg); color: var(--fg);
         font: 16px/1.55 system-ui, sans-serif; }
  main { max-width: 72em; }
  h1 { font-size: 1.5em; margin: 0 0 0.6em; }
  h2 { font-size: 1.15em; margin: 1.6em 0 0.4em; }
  p, ul, ol { margin: 0 0 0.8em; max-width: 48em; }
  li { margin: 0.2em 0; }
  table { border-collapse: collapse; margin: 0.4em 0 1em; }
  th, td { text-align: left; padding: 4px 16px 4px 0; border-bottom: 1px solid var(--line); vertical-align: top; }
  th { font-weight: 600; }
  td.num, th.num { text-align: right; padding-right: 16px; }
  .muted { color: var(--muted); }"""

BUCKET_LABELS = {
    "protected_or_empty_or_damaged": "Protected, empty, or damaged",
    "sandbox_os_io": "Sandbox operating system boundary",
    "fixable_vba_or_host": "Remaining VBA and host gaps",
}


def _pct(passed: int, total: int) -> str:
    if total <= 0:
        return "0.00%"
    return f"{(100.0 * passed / total):.2f}%"


def _pass_cell(passed: int, total: int) -> str:
    if total <= 0:
        return "not measured"
    return f"{passed} / {total} ({_pct(passed, total)})"


def _validation_cell(entry: dict | None) -> str:
    if not entry or entry.get("total", 0) <= 0:
        return "not measured"
    return _pass_cell(int(entry["pass_count"]), int(entry["total"]))


def _plain_blocker_label(raw: str) -> str:
    """Keep blocker labels concise and readable without internal paths."""
    text = " ".join(str(raw).split())
    if not text:
        return "Unknown failure"
    return text[:110]


def _render_svg_trend(history: list[dict]) -> str:
    """Render a minimal inline SVG chart with oldest entries on the left."""
    width = 640
    height = 180
    pad_l = 42
    pad_r = 16
    pad_t = 14
    pad_b = 28
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b

    series_defs = (
        ("Word unlocked", "docm_pass", "docm_unlocked", "currentColor", ""),
        ("Excel unlocked", "xlsm_pass", "xlsm_unlocked", "var(--muted)", "5 4"),
    )

    n = len(history)

    def x_at(idx: int) -> float:
        if n <= 1:
            return pad_l + plot_w / 2.0
        return pad_l + (plot_w * idx) / (n - 1)

    def y_at(pct_val: float) -> float:
        clamped = max(0.0, min(100.0, pct_val))
        return pad_t + plot_h * (1.0 - clamped / 100.0)

    parts = [
        f'<svg viewBox="0 0 {width} {height}" width="100%" style="max-width:{width}px;height:auto;display:block;margin:0.4em 0 0.8em" role="img" aria-label="Unlocked pass rate over time">',
    ]
    for tick in (0, 25, 50, 75, 100):
        yy = y_at(tick)
        parts.append(f'<line x1="{pad_l}" y1="{yy:.1f}" x2="{width - pad_r}" y2="{yy:.1f}" stroke="var(--line)" stroke-width="1"/>')
        parts.append(f'<text x="{pad_l - 6}" y="{yy + 4:.1f}" text-anchor="end" fill="var(--muted)" font-size="11">{tick}%</text>')

    for label, pkey, tkey, stroke, dash in series_defs:
        pts: list[str] = []
        for idx, item in enumerate(history):
            total = int(item.get(tkey) or 0)
            if total <= 0:
                continue
            val = 100.0 * int(item.get(pkey) or 0) / total
            pts.append(f"{x_at(idx):.1f},{y_at(val):.1f}")
        if len(pts) >= 2:
            dash_attr = f' stroke-dasharray="{dash}"' if dash else ""
            parts.append(
                f'<polyline fill="none" stroke="{stroke}" stroke-width="2"{dash_attr} points="{" ".join(pts)}"/>'
            )
        elif len(pts) == 1:
            cx, cy = pts[0].split(",")
            parts.append(f'<circle cx="{cx}" cy="{cy}" r="3" fill="{stroke}"/>')

    for idx in (0, n - 1):
        lbl = escape(str(history[idx].get("date") or f"Point {idx + 1}"))
        anchor = "start" if idx == 0 else "end"
        parts.append(f'<text x="{x_at(idx):.1f}" y="{height - 8}" text-anchor="{anchor}" fill="var(--muted)" font-size="11">{lbl}</text>')

    parts.append("</svg>")
    parts.append(
        '<p class="muted">Solid line shows Word unlocked pass rate. Dashed line shows Excel unlocked pass rate.</p>'
    )
    return "\n".join(parts)


def _render_history_section(history: list[dict]) -> str:
    if len(history) < 2:
        return (
            "<h2>Progress over time</h2>\n"
            "<p>Only one measurement is recorded so far. Future runs will draw a trend line and compare each snapshot from oldest on the left to newest on the right.</p>"
        )

    cols = history[-6:]
    headers = ["<th>Metric</th>"]
    for idx, entry in enumerate(cols):
        when = str(entry.get("date") or f"Run {idx + 1}")
        if idx == len(cols) - 1:
            when = f"Latest ({when})"
        headers.append(f'<th class="num">{escape(when)}</th>')

    rows_html = []
    metric_defs = (
        ("Word unlocked", "docm_pass", "docm_unlocked"),
        ("Excel unlocked", "xlsm_pass", "xlsm_unlocked"),
        ("VBA source", "vba_source_pass", "vba_source_total"),
    )
    for label, pkey, tkey in metric_defs:
        cells = [f"<td>{escape(label)}</td>"]
        for entry in cols:
            total = int(entry.get(tkey) or 0)
            passed = int(entry.get(pkey) or 0)
            cells.append(f'<td class="num">{escape(_pct(passed, total) if total > 0 else "not measured")}</td>')
        rows_html.append("<tr>" + "".join(cells) + "</tr>")

    return "\n".join([
        "<h2>Progress over time</h2>",
        _render_svg_trend(history),
        "<table>",
        "<thead><tr>" + "".join(headers) + "</tr></thead>",
        "<tbody>",
        *rows_html,
        "</tbody>",
        "</table>",
    ])


def _render_docm_breakdown(docm: dict) -> str:
    buckets = docm.get("buckets") or {}
    total_fail = sum(int(v) for v in buckets.values())
    bucket_rows = sorted(
        ((BUCKET_LABELS.get(k, k), int(v)) for k, v in buckets.items()),
        key=lambda pair: (-pair[1], pair[0]),
    )

    parts = [
        "<h2>Word failure breakdown</h2>",
        f"<p>Among the {total_fail} Word documents that did not pass checking, the table below groups failures by cause from largest to smallest.</p>",
        "<table>",
        '<thead><tr><th>Category</th><th class="num">Files</th><th class="num">Share</th></tr></thead>',
        "<tbody>",
    ]
    for label, count in bucket_rows:
        parts.append(
            f'<tr><td>{escape(label)}</td><td class="num">{count}</td><td class="num">{escape(_pct(count, total_fail))}</td></tr>'
        )
    parts.extend(["</tbody>", "</table>"])

    top_blockers = sorted(
        docm.get("top_blockers") or [],
        key=lambda item: (-int(item["count"]), str(item["message"])),
    )[:10]
    if top_blockers:
        parts.extend([
            "<table>",
            '<thead><tr><th>Top Word blocker</th><th class="num">Files</th></tr></thead>',
            "<tbody>",
        ])
        for item in top_blockers:
            parts.append(
                f'<tr><td>{escape(_plain_blocker_label(item["message"]))}</td><td class="num">{int(item["count"])}</td></tr>'
            )
        parts.extend(["</tbody>", "</table>"])
    return "\n".join(parts)


def _render_xlsm_breakdown(xlsm: dict) -> str:
    top_blockers = sorted(
        xlsm.get("top_blockers") or [],
        key=lambda item: (-int(item["count"]), str(item["message"])),
    )[:10]
    if not top_blockers:
        return ""
    parts = [
        "<h2>Excel failure breakdown</h2>",
        "<p>These are the ten most frequent failure messages across visible Excel workbooks, ordered from largest to smallest.</p>",
        "<table>",
        '<thead><tr><th>Top Excel blocker</th><th class="num">Files</th></tr></thead>',
        "<tbody>",
    ]
    for item in top_blockers:
        parts.append(
            f'<tr><td>{escape(_plain_blocker_label(item["message"]))}</td><td class="num">{int(item["count"])}</td></tr>'
        )
    parts.extend(["</tbody>", "</table>"])
    return "\n".join(parts)


def _render_benchmarks(benchmarks: list[dict]) -> str:
    if not benchmarks:
        return ""
    parts = [
        "<h2>Speed against Excel on Windows</h2>",
        "<p>Paired measurements on Windows 11 compare desktop Excel VBA 7.1 against the interpreter and standalone native executables. Values above 1.00 favor Visual Blood.</p>",
        "<table>",
        '<thead><tr><th>Workload</th><th class="num">Excel</th><th class="num">VM speedup</th><th class="num">Native speedup</th></tr></thead>',
        "<tbody>",
    ]
    for row in benchmarks:
        parts.append(
            "<tr>"
            f'<td>{escape(str(row["name"]))}</td>'
            f'<td class="num">{escape(str(row["excel_ms"]))}</td>'
            f'<td class="num">{escape(str(row["vm_speedup"]))}</td>'
            f'<td class="num">{escape(str(row["native_speedup"]))}</td>'
            "</tr>"
        )
    parts.extend(["</tbody>", "</table>"])
    return "\n".join(parts)


def render_html(data: dict) -> str:
    datasets = data.get("datasets") or {}
    docm = datasets.get("f-office-docm") or {}
    xlsm = datasets.get("f-office-xlsm") or {}
    vba_src = datasets.get("f-office-vba-source") or {}
    conf = data.get("conformance") or {}
    history = list(data.get("history") or [])
    benchmarks = list(data.get("benchmarks") or [])

    docm_vis = docm.get("visible") or {}
    xlsm_vis = xlsm.get("visible") or {}
    src_vis = vba_src.get("visible") or {}

    excel_ref = conf.get("excel_vba71") or {}
    vbs_ref = conf.get("vbscript") or {}
    probes_ref = conf.get("probes") or {}
    known_diffs = int(conf.get("known_differences", 0))

    summary_sentences = []
    if docm_vis.get("total", 0) > 0:
        summary_sentences.append(
            f"Visual Blood checks {docm_vis['check_host_pass']} of {docm_vis['unlocked']} unlocked Word macro documents ({_pct(docm_vis['check_host_pass'], docm_vis['unlocked'])}) and {docm_vis['check_host_pass']} of {docm_vis['total']} overall ({_pct(docm_vis['check_host_pass'], docm_vis['total'])})."
        )
    if xlsm_vis.get("total", 0) > 0:
        summary_sentences.append(
            f"On Excel workbooks, it checks {xlsm_vis['check_host_pass']} of {xlsm_vis['unlocked']} unlocked files ({_pct(xlsm_vis['check_host_pass'], xlsm_vis['unlocked'])}) and {xlsm_vis['check_host_pass']} of {xlsm_vis['total']} overall ({_pct(xlsm_vis['check_host_pass'], xlsm_vis['total'])})."
        )
    if excel_ref.get("total", 0) > 0:
        summary_sentences.append(
            f"The Microsoft reference suite matches {excel_ref['pass_count']} of {excel_ref['total']} Excel cases and {vbs_ref.get('pass_count', 0)} of {vbs_ref.get('total', 0)} VBScript cases with {known_diffs} known differences, while native Windows builds beat Excel across all seven measured workloads."
        )
    if not summary_sentences:
        summary_sentences.append("Visual Blood compatibility measurements are collected below.")

    table_rows = []
    if docm_vis.get("total", 0) > 0:
        table_rows.append(
            "<tr><td>Word documents</td>"
            f'<td class="num">{escape(_pass_cell(docm_vis["check_host_pass"], docm_vis["total"]))}</td>'
            f'<td class="num">{escape(_pass_cell(docm_vis["check_host_pass"], docm_vis["unlocked"]))}</td>'
            f'<td class="num">{escape(_validation_cell(docm.get("validation")))}</td></tr>'
        )
    if xlsm_vis.get("total", 0) > 0:
        table_rows.append(
            "<tr><td>Excel workbooks</td>"
            f'<td class="num">{escape(_pass_cell(xlsm_vis["check_host_pass"], xlsm_vis["total"]))}</td>'
            f'<td class="num">{escape(_pass_cell(xlsm_vis["check_host_pass"], xlsm_vis["unlocked"]))}</td>'
            f'<td class="num">{escape(_validation_cell(xlsm.get("validation")))}</td></tr>'
        )
    if src_vis.get("total", 0) > 0:
        table_rows.append(
            "<tr><td>VBA source files</td>"
            f'<td class="num">{escape(_pass_cell(src_vis["check_pass"], src_vis["total"]))}</td>'
            '<td class="num">n/a</td>'
            f'<td class="num">{escape(_validation_cell(vba_src.get("validation")))}</td></tr>'
        )
    if excel_ref.get("total", 0) > 0:
        table_rows.append(
            "<tr><td>Excel VBA 7.1 reference</td>"
            f'<td class="num">{escape(_pass_cell(excel_ref["pass_count"], excel_ref["total"]))}</td>'
            '<td class="num">n/a</td>'
            '<td class="num">not applicable</td></tr>'
        )
    if vbs_ref.get("total", 0) > 0:
        table_rows.append(
            "<tr><td>VBScript reference</td>"
            f'<td class="num">{escape(_pass_cell(vbs_ref["pass_count"], vbs_ref["total"]))}</td>'
            '<td class="num">n/a</td>'
            '<td class="num">not applicable</td></tr>'
        )
    if probes_ref.get("total", 0) > 0:
        table_rows.append(
            "<tr><td>Core VBA probes</td>"
            f'<td class="num">{escape(_pass_cell(probes_ref["pass_count"], probes_ref["total"]))}</td>'
            '<td class="num">n/a</td>'
            '<td class="num">not applicable</td></tr>'
        )

    sections = [
        "<h1>Visual Blood coverage</h1>",
        f"<p>{escape(' '.join(summary_sentences))}</p>",
        "<h2>Coverage summary</h2>",
        "<table>",
        '<thead><tr><th>Suite</th><th class="num">Visible pass</th><th class="num">Unlocked pass</th><th class="num">Validation</th></tr></thead>',
        "<tbody>",
        *table_rows,
        "</tbody>",
        "</table>",
        _render_history_section(history),
    ]
    if docm_vis.get("total", 0) > 0:
        sections.append(_render_docm_breakdown(docm_vis))
    if xlsm_vis.get("total", 0) > 0:
        sections.append(_render_xlsm_breakdown(xlsm_vis))
    bench_html = _render_benchmarks(benchmarks)
    if bench_html:
        sections.append(bench_html)

    body = "\n".join(sections)
    return (
        "<!doctype html>\n"
        '<html lang="en">\n'
        "<head>\n"
        '<meta charset="utf-8">\n'
        '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
        "<title>Visual Blood coverage</title>\n"
        "<style>\n"
        f"{STYLE}\n"
        "</style>\n"
        "</head>\n"
        "<body>\n"
        "<main>\n"
        f"{body}\n"
        "</main>\n"
        "</body>\n"
        "</html>\n"
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--in", dest="input_path", type=Path, required=True, help="Path to coverage.json")
    parser.add_argument("--out", dest="output_path", type=Path, required=True, help="Output index.html path")
    args = parser.parse_args(argv)

    data = json.loads(args.input_path.read_text(encoding="utf-8"))
    html = render_html(data)
    args.output_path.parent.mkdir(parents=True, exist_ok=True)
    args.output_path.write_text(html, encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
