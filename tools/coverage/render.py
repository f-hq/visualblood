#!/usr/bin/env python3
"""Render Visual Blood's private dark-theme coverage dashboard from coverage.json.

Matches the design language of F-Office's coverage dashboard:
- Always dark theme with validated color-vision-safe series tokens
- Sticky single-line header with segmented target switches, commit stamp, and ? help toggle
- 5-card KPI grid (first card 2-col headline, 4 secondary cards) with validation counts
- Interactive commit trend chart (Chart/Table + Range switches, hover crosshair tooltip)
- Documents breakdown table, two-column First symptoms with ranked horizontal bars,
  Holdout card, and Speed benchmark table
- Live-refreshes ./coverage.json every 60s with zero external network dependencies

Usage:
    python3 tools/coverage/render.py --in target/coverage/coverage.json --out target/coverage/index.html
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

HTML_TEMPLATE = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Visual Blood coverage</title>
  <style>
    :root {
      color-scheme: dark;
      --radius: 0.75rem;
      --background: #0d0d0d;
      --foreground: #f0efec;
      --card: #1a1a19;
      --card-foreground: #f0efec;
      --popover: #1a1a19;
      --popover-foreground: #f0efec;
      --primary: #f0efec;
      --primary-foreground: #1a1a19;
      --secondary: #2c2c2a;
      --secondary-foreground: #f0efec;
      --muted: #2c2c2a;
      --muted-foreground: #c3c2b7;
      --accent: #2c2c2a;
      --accent-foreground: #f0efec;
      --destructive: #d03b3b;
      --border: rgb(255 255 255 / 0.1);
      --input: rgb(255 255 255 / 0.1);
      --ring: #3987e5;
      --series-1: #3987e5;
      --series-2: #d95926;
      --series-3: #199e70;
      --series-4: #c98500;
      --series-5: #d55181;
      --series-6: #9085e9;
      --track: #184f95;
      --grid: #2c2c2a;
      --axis: #383835;
      --good: #0ca30c;
    }

    *, *::before, *::after {
      box-sizing: border-box;
      border-color: var(--border);
    }

    body {
      margin: 0;
      background: var(--background);
      color: var(--foreground);
      font-family: system-ui, -apple-system, "Segoe UI", sans-serif;
      font-size: 14px;
      line-height: 1.5;
      -webkit-font-smoothing: antialiased;
    }

    main {
      max-width: 72rem;
      margin: 0 auto;
      padding: 0 1.5rem 2.5rem;
    }

    .stack-6 > * + * { margin-top: 1.5rem; }
    .stack-4 > * + * { margin-top: 1rem; }
    .stack-3 > * + * { margin-top: 0.75rem; }
    .stack-2 > * + * { margin-top: 0.5rem; }
    .tabular { font-variant-numeric: tabular-nums; }
    .mono { font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace; }
    .muted { color: var(--muted-foreground); }
    .good { color: var(--good); }
    .bad { color: var(--destructive); }
    .small { font-size: 0.875rem; }
    .xs { font-size: 0.75rem; }

    /* Sticky single-line header */
    header.topbar {
      position: sticky;
      top: 0;
      z-index: 20;
      margin: 0 -1.5rem;
      padding: 0.75rem 1.5rem;
      background: var(--background);
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      gap: 0.5rem;
      border-bottom: 1px solid rgb(255 255 255 / 0.04);
    }

    .choice {
      display: inline-flex;
      align-items: center;
      border-radius: calc(var(--radius) - 4px);
      overflow: hidden;
      border: 1px solid var(--border);
      background: transparent;
    }

    .choice button {
      appearance: none;
      background: transparent;
      color: var(--muted-foreground);
      border: 0;
      border-right: 1px solid var(--border);
      padding: 0.375rem 0.75rem;
      font: inherit;
      font-size: 0.8125rem;
      font-weight: 500;
      cursor: pointer;
      transition: background 120ms ease, color 120ms ease;
    }

    .choice button:last-child { border-right: 0; }
    .choice button:hover { background: rgb(255 255 255 / 0.05); color: var(--foreground); }
    .choice button[aria-pressed="true"] {
      background: var(--accent);
      color: var(--accent-foreground);
    }
    .choice button:focus-visible, .help-btn:focus-visible, .bar-row:focus-visible {
      outline: 2px solid var(--ring);
      outline-offset: -2px;
    }

    .measured {
      margin: 0 0 0 auto;
      font-size: 0.875rem;
      color: var(--muted-foreground);
    }

    .help-btn {
      appearance: none;
      width: 1.85rem;
      height: 1.85rem;
      border-radius: calc(var(--radius) - 4px);
      border: 1px solid var(--border);
      background: transparent;
      color: var(--muted-foreground);
      font: inherit;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
    }
    .help-btn:hover { background: var(--accent); color: var(--foreground); }
    .help-btn[aria-pressed="true"] { background: var(--accent); color: var(--foreground); border-color: var(--ring); }

    .about {
      padding: 0.75rem 1rem;
      border: 1px solid var(--border);
      border-radius: var(--radius);
      background: rgb(255 255 255 / 0.02);
      color: var(--muted-foreground);
      font-size: 0.875rem;
    }
    .about p { margin: 0 0 0.5rem; max-width: 60rem; }
    .about p:last-child { margin-bottom: 0; }

    /* KPI cards grid */
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      gap: 1rem;
    }

    @media (max-width: 960px) {
      .kpi-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    }

    .card {
      background: var(--card);
      color: var(--card-foreground);
      border: 1px solid var(--border);
      border-radius: var(--radius);
    }

    .kpi-card {
      padding: 1rem 1.25rem;
      display: flex;
      flex-direction: column;
      gap: 0.25rem;
    }

    .kpi-card.first { grid-column: span 2; }

    .kpi-label {
      margin: 0;
      font-size: 0.875rem;
      font-weight: 400;
      color: var(--muted-foreground);
    }

    .kpi-val {
      margin: 0;
      font-weight: 600;
      letter-spacing: -0.025em;
      line-height: 1.15;
      font-size: 1.5rem;
    }

    .kpi-card.first .kpi-val { font-size: 2.25rem; }

    .kpi-sub {
      margin: 0;
      font-size: 0.875rem;
      color: var(--muted-foreground);
    }

    .kpi-val-line {
      margin: 0;
      font-size: 0.75rem;
      color: var(--muted-foreground);
    }

    .kpi-extra {
      margin-top: 0.35rem;
      padding-top: 0.45rem;
      border-top: 1px solid var(--border);
      font-size: 0.75rem;
      color: var(--muted-foreground);
    }
    .kpi-extra p { margin: 0.1rem 0 0; }

    /* Part cards */
    .part-head {
      padding: 1.25rem 1.5rem 0.5rem;
    }
    .part-head h2 {
      margin: 0;
      font-size: 1rem;
      font-weight: 600;
      letter-spacing: -0.01em;
    }
    .part-help {
      margin: 0.5rem 0 0;
      font-size: 0.875rem;
      color: var(--muted-foreground);
      max-width: 60rem;
    }
    .part-body {
      padding: 0.5rem 1.5rem 1.35rem;
    }

    /* Trend controls & chart */
    .controls {
      display: flex;
      flex-wrap: wrap;
      gap: 0.5rem;
      margin-bottom: 0.75rem;
    }

    .legend {
      list-style: none;
      margin: 0 0 0.75rem;
      padding: 0;
      display: flex;
      flex-wrap: wrap;
      gap: 0.35rem 1rem;
      font-size: 0.875rem;
      color: var(--muted-foreground);
    }
    .legend li { display: inline-flex; align-items: center; gap: 0.45rem; }
    .legend-swatch {
      width: 1rem;
      height: 2px;
      border-radius: 999px;
      display: inline-block;
    }

    .chart-wrap {
      position: relative;
      width: 100%;
    }
    .chart-svg {
      display: block;
      width: 100%;
      height: 280px;
      overflow: visible;
    }

    .chart-tooltip {
      position: absolute;
      pointer-events: none;
      background: var(--popover);
      color: var(--popover-foreground);
      border: 1px solid var(--border);
      border-radius: calc(var(--radius) - 4px);
      padding: 0.5rem 0.75rem;
      font-size: 0.75rem;
      box-shadow: 0 8px 24px rgb(0 0 0 / 0.45);
      z-index: 10;
      min-width: 13rem;
      display: none;
    }
    .chart-tooltip.open { display: block; }
    .tt-head { font-weight: 600; margin: 0 0 0.3rem; }
    .tt-row { display: flex; align-items: center; gap: 0.45rem; margin: 0.15rem 0; }
    .tt-dot { width: 0.5rem; height: 0.5rem; border-radius: 999px; flex: 0 0 auto; }
    .tt-val { margin-left: auto; font-variant-numeric: tabular-nums; }
    .tt-note { margin: 0.35rem 0 0; color: var(--muted-foreground); max-width: 18rem; }

    /* Tables */
    .table-scroll {
      max-height: 20rem;
      overflow-y: auto;
      overflow-x: auto;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.875rem;
    }

    th, td {
      padding: 0.55rem 0.75rem 0.55rem 0;
      text-align: left;
      border-bottom: 1px solid var(--border);
      vertical-align: middle;
    }

    th {
      color: var(--muted-foreground);
      font-weight: 500;
      font-size: 0.8125rem;
      white-space: nowrap;
    }

    th.num, td.num { text-align: right; padding-right: 0; padding-left: 1rem; white-space: nowrap; }
    tbody tr:last-child td { border-bottom: 0; }
    tbody tr:hover { background: rgb(255 255 255 / 0.025); }
    td.strong { font-weight: 600; }

    /* Two-column symptoms grid + RankBars */
    .two-col {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 1.5rem;
      align-items: start;
    }

    @media (max-width: 900px) {
      .two-col { grid-template-columns: minmax(0, 1fr); }
    }

    .sec-title {
      margin: 0 0 0.5rem;
      font-size: 0.9375rem;
      font-weight: 500;
    }

    .phase-head {
      display: flex;
      align-items: baseline;
      justify-content: space-between;
      gap: 1rem;
    }
    .phase-head h4 {
      margin: 0;
      font-size: 0.875rem;
      font-weight: 500;
    }

    .rank-list {
      list-style: none;
      margin: 0.35rem 0 0;
      padding: 0;
      display: flex;
      flex-direction: column;
      gap: 0.2rem;
    }

    .bar-row {
      position: relative;
      border-radius: calc(var(--radius) - 6px);
      padding: 0.3rem 0.4rem;
      cursor: default;
    }
    .bar-row:hover { background: var(--muted); }

    .bar-top {
      display: flex;
      align-items: baseline;
      justify-content: space-between;
      gap: 0.75rem;
      font-size: 0.875rem;
    }
    .bar-label {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      display: inline-flex;
      align-items: center;
      gap: 0.45rem;
      min-width: 0;
    }
    .bar-track {
      margin-top: 0.25rem;
      height: 0.5rem;
      width: 100%;
    }
    .bar-fill {
      height: 100%;
      border-radius: 0 4px 4px 0;
      background: var(--series-1);
      min-width: 3px;
    }
    .bar-fill.s2 { background: var(--series-2); }
    .bar-fill.s3 { background: var(--series-3); }
    .bar-fill.s4 { background: var(--series-4); }

    .bar-tip {
      display: none;
      position: absolute;
      right: 0.4rem;
      top: -1.7rem;
      background: var(--popover);
      border: 1px solid var(--border);
      color: var(--popover-foreground);
      padding: 0.2rem 0.5rem;
      border-radius: 4px;
      font-size: 0.75rem;
      white-space: nowrap;
      box-shadow: 0 4px 12px rgb(0 0 0 / 0.4);
      z-index: 15;
    }
    .bar-row:hover .bar-tip, .bar-row:focus .bar-tip { display: block; }

    details.more { margin-top: 0.35rem; font-size: 0.8125rem; }
    details.more summary { cursor: pointer; color: var(--muted-foreground); }

    .dot {
      width: 0.5rem;
      height: 0.5rem;
      border-radius: 999px;
      flex: 0 0 auto;
    }
    .hidden { display: none !important; }
  </style>
</head>
<body>
  <main id="app" class="stack-6"></main>
  <script id="initial-coverage" type="application/json">__INITIAL_JSON__</script>
  <script>
  (() => {
    const KEEP_PER_BUCKET = 6;
    const SERIES_COLORS = {
      primary: "var(--series-1)",
      unlocked: "var(--series-3)",
      all: "var(--series-2)",
      inspect: "var(--series-4)",
      conformance: "var(--series-6)"
    };
    const BUCKET_META = [
      {
        key: "fixable_vba_or_host",
        title: "Missing support",
        hint: "Readable macros failing on missing VBA or Office features.",
        color: "var(--series-1)",
        cls: ""
      },
      {
        key: "sandbox_os_io",
        title: "Blocked by sandbox",
        hint: "Disk and shell calls refused on purpose in the sandbox (Open, Dir, Shell, GetObject, ChDir).",
        color: "var(--series-2)",
        cls: "s2"
      }
    ];

    const TARGETS = [
      { value: "word", label: "Word" },
      { value: "excel", label: "Excel" },
      { value: "source", label: "VBA files" },
      { value: "all", label: "All" }
    ];

    const RANGES = [
      { value: "day", label: "24 hours" },
      { value: "week", label: "7 days" },
      { value: "all", label: "All" }
    ];

    const VIEWS = [
      { value: "chart", label: "Chart" },
      { value: "table", label: "Table" }
    ];

    function readInitial() {
      const el = document.getElementById("initial-coverage");
      try { return JSON.parse(el ? el.textContent : "{}"); } catch { return {}; }
    }

    function getParam(key, allowed, fallback) {
      const sp = new URLSearchParams(window.location.search);
      const val = sp.get(key);
      return allowed.includes(val) ? val : fallback;
    }

    function setParam(key, val) {
      const url = new URL(window.location.href);
      url.searchParams.set(key, val);
      window.history.replaceState(null, "", url.toString());
    }

    const fmtInt = (n) => Number(n || 0).toLocaleString("en-US");
    const pctNum = (part, whole) => (whole > 0 ? (100 * part) / whole : null);
    const fmtPct = (part, whole) => {
      const p = pctNum(part, whole);
      return p === null ? "–" : `${p.toFixed(1)}%`;
    };
    const esc = (s) => String(s ?? "")
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;");

    function relAgo(isoOrDate) {
      if (!isoOrDate) return "just now";
      const t = Date.parse(isoOrDate);
      if (Number.isNaN(t)) return isoOrDate;
      const diffSec = Math.max(0, Math.round((Date.now() - t) / 1000));
      if (diffSec < 60) return `${diffSec}s ago`;
      const min = Math.round(diffSec / 60);
      if (min < 60) return `${min}m ago`;
      const hr = Math.round(min / 60);
      if (hr < 48) return `${hr}h ago`;
      return isoOrDate.slice(0, 10);
    }

    let state = {
      data: readInitial(),
      target: getParam("target", TARGETS.map(t => t.value), "word"),
      range: getParam("range", RANGES.map(r => r.value), "all"),
      view: getParam("view", VIEWS.map(v => v.value), "chart"),
      help: false
    };

    function datasetFor(target, data) {
      const ds = data.datasets || {};
      if (target === "word") return { key: "f-office-docm", name: "Word (.docm/.dotm)", hostFlag: "--host word", entry: ds["f-office-docm"] || {} };
      if (target === "excel") return { key: "f-office-xlsm", name: "Excel (.xlsm/.xlam)", hostFlag: "--host excel", entry: ds["f-office-xlsm"] || {} };
      if (target === "source") return { key: "f-office-vba-source", name: "VBA / VBScript source", hostFlag: "standalone", entry: ds["f-office-vba-source"] || {} };
      return { key: "all", name: "All real-world datasets", hostFlag: "combined", entry: combineAll(ds) };
    }

    function combineAll(ds) {
      const docm = ds["f-office-docm"] || {};
      const xlsm = ds["f-office-xlsm"] || {};
      const src = ds["f-office-vba-source"] || {};
      const dv = docm.visible || {}, xv = xlsm.visible || {}, sv = src.visible || {};
      const dval = docm.validation || null, xval = xlsm.validation || null, sval = src.validation || null;
      const sumBucket = (k) => (dv.buckets?.[k] || 0) + (xv.buckets?.[k] || 0) + (sv.buckets?.[k] || 0);
      const REASON_KEYS = ["broken_syntax", "compiled_stub", "missing_external_ref", "win32_declare_only", "unsupported_cp0"];
      const excluded_by_reason = {};
      for (const rk of REASON_KEYS) {
        excluded_by_reason[rk] = (dv.excluded_by_reason?.[rk] || 0) + (xv.excluded_by_reason?.[rk] || 0);
      }
      const excluded_broken = (dv.excluded_broken || 0) + (xv.excluded_broken || 0);
      const mergedBlockers = new Map();
      for (const list of [dv.top_blockers || [], xv.top_blockers || [], sv.top_blockers || []]) {
        for (const b of list) {
          const prev = mergedBlockers.get(b.message);
          if (prev) prev.count += b.count;
          else mergedBlockers.set(b.message, { message: b.message, count: b.count, bucket: b.bucket || "fixable_vba_or_host" });
        }
      }
      const top_blockers = [...mergedBlockers.values()].sort((a, b) => b.count - a.count || a.message.localeCompare(b.message));
      const visible = {
        total: (dv.total || 0) + (xv.total || 0) + (sv.total || 0),
        inspect_ok: (dv.inspect_ok || 0) + (xv.inspect_ok || 0),
        unlocked: (dv.unlocked || 0) + (xv.unlocked || 0) + (sv.total || 0),
        unlocked_non_empty: (dv.unlocked_non_empty || 0) + (xv.unlocked_non_empty || 0) + (sv.total || 0),
        check_readable: (dv.check_readable ?? dv.unlocked_non_empty ?? dv.total ?? 0) + (xv.check_readable ?? xv.unlocked_non_empty ?? xv.total ?? 0) + (sv.total || 0),
        raw_check_readable: (dv.raw_check_readable ?? ((dv.check_readable ?? dv.unlocked_non_empty ?? dv.total ?? 0) + (dv.excluded_broken || 0))) + (xv.raw_check_readable ?? ((xv.check_readable ?? xv.unlocked_non_empty ?? xv.total ?? 0) + (xv.excluded_broken || 0))) + (sv.total || 0),
        view_locked: (dv.view_locked ?? dv.protected ?? 0) + (xv.view_locked ?? xv.protected ?? 0),
        no_std_module: (dv.no_std_module || 0) + (xv.no_std_module || 0),
        protected: (dv.protected || 0) + (xv.protected || 0),
        timed_out: (dv.timed_out || 0) + (xv.timed_out || 0) + (sv.timed_out || 0),
        check_host_timeouts: (dv.check_host_timeouts || 0) + (xv.check_host_timeouts || 0) + (sv.timed_out || 0),
        damaged: (dv.damaged || 0) + (xv.damaged || 0),
        damaged_host_fail: (dv.damaged_host_fail ?? dv.damaged ?? 0) + (xv.damaged_host_fail ?? xv.damaged ?? 0),
        excluded_broken,
        excluded_by_reason,
        pass_count: (dv.pass_count || 0) + (xv.pass_count || 0) + (sv.pass_count || 0),
        check_standalone_pass: (dv.check_standalone_pass || 0) + (xv.check_standalone_pass || 0) + (sv.pass_count || 0),
        check_standalone_pass_readable: (dv.check_standalone_pass_readable ?? dv.check_standalone_pass ?? 0) + (xv.check_standalone_pass_readable ?? xv.check_standalone_pass ?? 0) + (sv.pass_count || 0),
        check_standalone_pass_raw: (dv.check_standalone_pass_raw ?? dv.check_standalone_pass ?? 0) + (xv.check_standalone_pass_raw ?? xv.check_standalone_pass ?? 0) + (sv.pass_count || 0),
        check_host_pass: (dv.pass_count || 0) + (xv.pass_count || 0) + (sv.pass_count || 0),
        buckets: {
          protected_or_empty_or_damaged: sumBucket("protected_or_empty_or_damaged"),
          timed_out: sumBucket("timed_out"),
          sandbox_os_io: sumBucket("sandbox_os_io"),
          fixable_vba_or_host: sumBucket("fixable_vba_or_host")
        },
        top_blockers
      };
      let validation = null;
      if (dval || xval || sval) {
        validation = {
          total: (dval?.total || 0) + (xval?.total || 0) + (sval?.total || 0),
          inspect_ok: (dval?.inspect_ok || 0) + (xval?.inspect_ok || 0),
          unlocked: (dval?.unlocked || 0) + (xval?.unlocked || 0) + (sval?.total || 0),
          unlocked_non_empty: (dval?.unlocked_non_empty || 0) + (xval?.unlocked_non_empty || 0) + (sval?.total || 0),
          check_readable: (dval?.check_readable ?? dval?.unlocked_non_empty ?? dval?.total ?? 0) + (xval?.check_readable ?? xval?.unlocked_non_empty ?? xval?.total ?? 0) + (sval?.total || 0),
          view_locked: (dval?.view_locked ?? dval?.protected ?? 0) + (xval?.view_locked ?? xval?.protected ?? 0),
          no_std_module: (dval?.no_std_module || 0) + (xval?.no_std_module || 0),
          pass_count: (dval?.pass_count || 0) + (xval?.pass_count || 0) + (sval?.pass_count || 0),
          check_standalone_pass: (dval?.check_standalone_pass || 0) + (xval?.check_standalone_pass || 0) + (sval?.pass_count || 0),
          check_host_pass: (dval?.pass_count || 0) + (xval?.pass_count || 0) + (sval?.pass_count || 0)
        };
      }
      return { visible, validation, holdout: null };
    }

    function readableCount(v) {
      if (!v) return 0;
      return v.check_readable ?? v.unlocked_non_empty ?? v.unlocked ?? v.total ?? 0;
    }

    function suiteStatus(suite) {
      if (!suite || suite.pass_count === null || suite.pass_count === undefined || suite.total === null || suite.total === undefined) {
        return { measured: false, label: "Not run", sub: suite?.total ? `${fmtInt(suite.total)} recorded cases` : "no results recorded", cls: "muted", diffs: "–", pass: null, whole: suite?.total ?? 0 };
      }
      const isStale = suite.status === "stale";
      const diffs = suite.known_differences !== null && suite.known_differences !== undefined
        ? fmtInt(suite.known_differences)
        : fmtInt(Math.max(0, suite.total - suite.pass_count));
      const allPass = !isStale && suite.pass_count === suite.total && (suite.known_differences ?? 0) === 0;
      return {
        measured: !isStale,
        stale: isStale,
        label: isStale ? `${fmtInt(suite.pass_count)} / ${fmtInt(suite.total)} (stale)` : `${fmtInt(suite.pass_count)} / ${fmtInt(suite.total)}`,
        sub: isStale ? "stale measurement" : `${fmtInt(suite.pass_count)} of ${fmtInt(suite.total)}`,
        cls: allPass ? "strong good" : "muted",
        diffs,
        pass: suite.pass_count,
        whole: suite.total
      };
    }

    function kpiCards(target, dsInfo, conf) {
      const v = dsInfo.entry.visible || {};
      const val = dsInfo.entry.validation || null;
      const xl = suiteStatus(conf.excel_vba71);
      const vbs = suiteStatus(conf.vbscript);
      const probes = suiteStatus(conf.probes);
      const wordScenarios = suiteStatus(conf.word_scenarios);
      const excelScenarios = suiteStatus(conf.excel_scenarios);
      const fileioScenarios = suiteStatus(conf.fileio_scenarios);

      const readable = readableCount(v);
      const rawReadable = v.raw_check_readable ?? (readable + (v.excluded_broken || 0));
      const valReadable = val ? readableCount(val) : null;
      const passed = v.pass_count || 0;
      const sandboxCount = v.buckets?.sandbox_os_io ?? (v.top_blockers || []).filter(b => b.bucket === "sandbox_os_io").reduce((a, b) => a + b.count, 0);
      const missingCount = v.buckets?.fixable_vba_or_host ?? Math.max(0, readable - passed - sandboxCount);
      const nonSandboxDenom = Math.max(0, readable - sandboxCount);

      return [
        {
          label: "Compiles cleanly",
          part: passed,
          whole: readable,
          unit: "files",
          valPart: val ? val.pass_count : null,
          valWhole: valReadable,
          valLabel: "Blind validation (unfiltered)",
          extra: [
            (v.excluded_broken || 0) > 0
              ? `Visible raw (before ${fmtInt(v.excluded_broken)} exclusions): ${fmtPct(passed, rawReadable)} (${fmtInt(passed)} of ${fmtInt(rawReadable)} files)`
              : null,
            nonSandboxDenom > 0 && sandboxCount > 0
              ? `Excluding sandbox refusals: ${fmtPct(passed, nonSandboxDenom)} (${fmtInt(passed)} of ${fmtInt(nonSandboxDenom)} files)`
              : null,
            val ? `Blind validation (unfiltered): ${fmtPct(val.pass_count, valReadable)} (${fmtInt(val.pass_count)} of ${fmtInt(valReadable)} files)` : "Validation: not measured"
          ].filter(Boolean)
        },
        {
          label: "Blocked by sandbox",
          part: sandboxCount,
          whole: readable,
          unit: "files",
          note: "Open, Dir, Close #, etc."
        },
        {
          label: "Missing support",
          part: missingCount,
          whole: readable,
          unit: "files",
          note: "missing VBA or Office features"
        },
        {
          label: "Matches Excel",
          part: xl.pass,
          whole: xl.whole,
          unit: "cases",
          subOverride: xl.pass === null ? "Not run" : (xl.stale ? `${fmtInt(xl.pass)} of ${fmtInt(xl.whole)} cases (stale)` : null),
          note: xl.pass === null
            ? "Run --run-conformance to measure"
            : `VBScript ${vbs.label} · Probes ${probes.label} · ${xl.diffs} diffs`
        },
        {
          label: "Word scenarios",
          part: wordScenarios.pass,
          whole: wordScenarios.whole,
          unit: "scenarios",
          subOverride: wordScenarios.pass === null ? "Not run" : (wordScenarios.stale ? `${fmtInt(wordScenarios.pass)} of ${fmtInt(wordScenarios.whole)} scenarios (stale)` : null),
          note: wordScenarios.pass === null ? "editing parity vs Word (not run)" : "editing parity vs Word"
        }
      ];
    }

    function seriesFor(target) {
      const docmDenom = (h) => h.docm_check_readable ?? h.docm_readable ?? h.docm_unlocked ?? h.docm_total;
      const xlsmDenom = (h) => h.xlsm_check_readable ?? h.xlsm_readable ?? h.xlsm_unlocked ?? h.xlsm_total;
      if (target === "word") {
        return [
          { key: "word", label: "Word compiles", color: SERIES_COLORS.primary, strong: true, fn: (h) => pctNum(h.docm_pass, docmDenom(h)) },
          { key: "excel", label: "Excel compiles", color: SERIES_COLORS.unlocked, fn: (h) => pctNum(h.xlsm_pass, xlsmDenom(h)) }
        ];
      }
      if (target === "excel") {
        return [
          { key: "excel", label: "Excel compiles", color: SERIES_COLORS.primary, strong: true, fn: (h) => pctNum(h.xlsm_pass, xlsmDenom(h)) },
          { key: "word", label: "Word compiles", color: SERIES_COLORS.unlocked, fn: (h) => pctNum(h.docm_pass, docmDenom(h)) }
        ];
      }
      if (target === "source") {
        return [
          { key: "source", label: "VBA files compile", color: SERIES_COLORS.primary, strong: true, fn: (h) => pctNum(h.vba_source_pass, h.vba_source_total) },
          { key: "word", label: "Word compiles", color: SERIES_COLORS.unlocked, fn: (h) => pctNum(h.docm_pass, docmDenom(h)) }
        ];
      }
      return [
        { key: "word", label: "Word compiles", color: SERIES_COLORS.primary, strong: true, fn: (h) => pctNum(h.docm_pass, docmDenom(h)) },
        { key: "excel", label: "Excel compiles", color: SERIES_COLORS.unlocked, fn: (h) => pctNum(h.xlsm_pass, xlsmDenom(h)) },
        { key: "source", label: "VBA files compile", color: SERIES_COLORS.all, fn: (h) => pctNum(h.vba_source_pass, h.vba_source_total) }
      ];
    }

    function filterHistory(history, rangeKey) {
      if (!Array.isArray(history) || history.length === 0) return [];
      if (rangeKey === "all") return history;
      const cutoffMs = Date.now() - (rangeKey === "day" ? 86400e3 : 7 * 86400e3);
      const filtered = history.filter((h) => {
        const t = Date.parse(h.measured_at || h.date || "");
        return Number.isNaN(t) || t >= cutoffMs;
      });
      return filtered.length > 0 ? filtered : history;
    }

    function renderChoice(name, options, activeVal) {
      return `<div class="choice" role="group" aria-label="${esc(name)}" data-choice="${esc(name)}">` +
        options.map(o => `<button type="button" data-value="${esc(o.value)}" aria-pressed="${o.value === activeVal ? "true" : "false"}">${esc(o.label)}</button>`).join("") +
        `</div>`;
    }

    function renderRankBars(items, scale, total, barCls = "", showDot = false) {
      if (!items.length) return `<p class="small muted">none</p>`;
      const dotColor = (b) => (BUCKET_META.find(m => m.key === b)?.color || "var(--series-1)");
      return `<ul class="rank-list">` + items.map((item) => {
        const w = Math.max(0.5, scale > 0 ? (100 * item.count) / scale : 0);
        const shareStr = fmtPct(item.count, total);
        return `<li>
          <div class="bar-row" tabindex="0">
            <div class="bar-top">
              <span class="bar-label" title="${esc(item.message)}">${showDot ? `<span class="dot" style="background:${dotColor(item.bucket)}"></span>` : ""}${esc(item.message)}</span>
              <span class="muted tabular">${fmtInt(item.count)}</span>
            </div>
            <div class="bar-track" aria-hidden="true"><div class="bar-fill ${barCls}" style="width:${w.toFixed(2)}%"></div></div>
            <span class="bar-tip">${fmtInt(item.count)} files, ${shareStr} of ${fmtInt(total)}</span>
          </div>
        </li>`;
      }).join("") + `</ul>`;
    }

    function renderChart(rows, series) {
      const W = 920, H = 260, padL = 44, padR = 165, padT = 14, padB = 30;
      const plotW = W - padL - padR, plotH = H - padT - padB;
      const n = rows.length;
      const xAt = (i) => n <= 1 ? padL + plotW / 2 : padL + (plotW * i) / (n - 1);
      const yAt = (v) => padT + plotH * (1 - Math.max(0, Math.min(100, v)) / 100);

      let svg = `<svg class="chart-svg" viewBox="0 0 ${W} ${H}" preserveAspectRatio="none" role="img" aria-label="Coverage trend over commits of main">`;
      for (const tick of [0, 25, 50, 75, 100]) {
        const y = yAt(tick).toFixed(1);
        svg += `<line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="var(--grid)" stroke-width="1"/>`;
        svg += `<text x="${padL - 8}" y="${(Number(y) + 4).toFixed(1)}" text-anchor="end" fill="var(--muted-foreground)" font-size="11">${tick}%</text>`;
      }
      svg += `<line x1="${padL}" y1="${padT + plotH}" x2="${W - padR}" y2="${padT + plotH}" stroke="var(--axis)" stroke-width="1"/>`;

      const endLabels = [];
      for (const s of series) {
        const pts = [];
        rows.forEach((r, i) => {
          const val = s.fn(r);
          if (val !== null && !Number.isNaN(val)) pts.push({ i, x: xAt(i), y: yAt(val), val });
        });
        if (pts.length >= 2) {
          const d = pts.map((p, idx) => `${idx === 0 ? "M" : "L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
          svg += `<path d="${d}" fill="none" stroke="${s.color}" stroke-width="${s.strong ? 2.5 : 1.75}" stroke-linejoin="round" stroke-linecap="round"/>`;
        }
        for (const p of pts) {
          svg += `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="${s.strong ? 3.5 : 2.8}" fill="${s.color}"/>`;
        }
        if (pts.length > 0) {
          const last = pts[pts.length - 1];
          endLabels.push({ y: last.y, rawY: last.y, x: last.x + 8, label: `${s.label.split(" (")[0]} ${last.val.toFixed(1)}%`, color: s.color });
        }
      }

      // Avoid end-label collisions cleanly
      endLabels.sort((a, b) => a.y - b.y);
      for (let i = 1; i < endLabels.length; i++) {
        if (endLabels[i].y - endLabels[i - 1].y < 18) endLabels[i].y = endLabels[i - 1].y + 18;
      }
      for (const l of endLabels) {
        svg += `<text x="${(W - padR + 8).toFixed(1)}" y="${(l.y + 4).toFixed(1)}" fill="var(--muted-foreground)" font-size="11">${esc(l.label)}</text>`;
      }

      // X-axis labels
      rows.forEach((r, i) => {
        const show = n <= 8 || i === 0 || i === n - 1 || i % Math.ceil(n / 6) === 0;
        if (!show) return;
        const anchor = i === 0 && n > 1 ? "start" : (i === n - 1 && n > 1 ? "end" : "middle");
        svg += `<text x="${xAt(i).toFixed(1)}" y="${H - 8}" text-anchor="${anchor}" fill="var(--muted-foreground)" font-size="11" class="mono">${esc(String(r.commit || "").slice(0, 7))}</text>`;
      });

      // Interactive hover columns
      svg += `<line id="chart-crosshair" x1="0" y1="${padT}" x2="0" y2="${padT + plotH}" stroke="var(--axis)" stroke-dasharray="3 3" visibility="hidden"/>`;
      rows.forEach((r, i) => {
        const cx = xAt(i);
        const colW = n <= 1 ? plotW : plotW / Math.max(1, n - 1);
        const rx = Math.max(padL, cx - colW / 2);
        const rw = Math.min(W - padR - rx, colW);
        svg += `<rect class="hover-col" data-idx="${i}" x="${rx.toFixed(1)}" y="${padT}" width="${Math.max(12, rw).toFixed(1)}" height="${plotH}" fill="transparent" style="cursor:crosshair"/>`;
      });
      svg += `</svg>`;

      const legend = `<ul class="legend">` + series.map(s =>
        `<li><span class="legend-swatch" style="background:${s.color}"></span>${esc(s.label)}</li>`
      ).join("") + `</ul>`;

      return `${legend}<div class="chart-wrap">${svg}<div id="chart-tooltip" class="chart-tooltip"></div></div>`;
    }

    function renderTrendTable(rows, series) {
      const rev = [...rows].reverse();
      return `<div class="table-scroll"><table class="tabular"><thead><tr>
        <th>Commit</th><th>Date</th>
        ${series.map(s => `<th class="num">${esc(s.label)}</th>`).join("")}
        <th>Change</th>
      </tr></thead><tbody>
        ${rev.map(r => `<tr>
          <td class="mono">${esc(String(r.commit || "").slice(0, 7))}</td>
          <td class="muted">${esc(r.date || "")}</td>
          ${series.map(s => { const v = s.fn(r); return `<td class="num">${v === null ? "–" : v.toFixed(1) + "%"}</td>`; }).join("")}
          <td class="muted">${esc(r.subject || "")}</td>
        </tr>`).join("")}
      </tbody></table></div>`;
    }

    function render() {
      const { data, target, range, view, help } = state;
      const meta = data.meta || {};
      const dsInfo = datasetFor(target, data);
      const v = dsInfo.entry.visible || {};
      const val = dsInfo.entry.validation || null;
      const holdout = dsInfo.entry.holdout || null;
      const conf = data.conformance || {};
      const history = filterHistory(data.history || [], range);
      const series = seriesFor(target);
      const cards = kpiCards(target, dsInfo, conf);
      const blockers = v.top_blockers || [];
      const failTotal = Math.max(0, (v.total || 0) - (v.pass_count || 0));
      const benchmarks = data.benchmarks || [];

      const measuredHtml = meta.commit
        ? `main <span class="mono">${esc(String(meta.commit).slice(0, 7))}</span>, measured <span title="${esc(meta.measured_at || meta.date || "")}">${esc(relAgo(meta.measured_at || meta.date))}</span>`
        : "not measured";

      const docmTotal = ((data.datasets || {})["f-office-docm"]?.visible?.total || 0) + ((data.datasets || {})["f-office-docm"]?.validation?.total || 0);
      const xlsmTotal = ((data.datasets || {})["f-office-xlsm"]?.visible?.total || 0) + ((data.datasets || {})["f-office-xlsm"]?.validation?.total || 0);
      const srcTotal = ((data.datasets || {})["f-office-vba-source"]?.visible?.total || 0) + ((data.datasets || {})["f-office-vba-source"]?.validation?.total || 0);
      const aboutHtml = help ? `<div role="note" aria-label="About this page" class="about">
        <p>Visual Blood coverage tracks real-world macro compatibility across curated Office and VBA files (${fmtInt(docmTotal)} Word .docm/.dotm, ${fmtInt(xlsmTotal)} Excel .xlsm/.xlam, ${fmtInt(srcTotal)} VBA/VBScript source measured in visible + validation splits) split by source domain into visible (70%), validation (15%), and holdout (15%).</p>
        <p>This page reads coverage.json and holds aggregate totals and visible blocker counts only — never a document ID, filename, or URL. Validation and holdout splits stay unopened and unfiltered during development (zero manual exclusions).</p>
        <p>Timeouts and crashes remain in the denominator as failures. View-locked projects are compiled just like Word and Excel, so they remain in the denominator too.</p>
      </div>` : "";

      const kpiHtml = `<section aria-label="Headline coverage" class="kpi-grid tabular">` +
        cards.map((c, idx) => `
          <div class="card kpi-card ${idx === 0 ? "first" : ""}">
            <h3 class="kpi-label">${esc(c.label)}</h3>
            <p class="kpi-val">${c.part === null ? "–" : fmtPct(c.part, c.whole)}</p>
            <p class="kpi-sub">${c.subOverride ? esc(c.subOverride) : (c.part === null ? "Not run" : `${fmtInt(c.part)} of ${fmtInt(c.whole)} ${esc(c.unit)}`)}</p>
            ${c.valPart !== undefined ? `<p class="kpi-val-line">${esc(c.valLabel || "Validation")} ${c.valPart === null ? "not measured" : fmtPct(c.valPart, c.valWhole)}</p>` : ""}
            ${c.note ? `<p class="kpi-val-line">${esc(c.note)}</p>` : ""}
            ${c.extra ? `<div class="kpi-extra">${c.extra.map(line => `<p>${esc(line)}</p>`).join("")}</div>` : ""}
          </div>
        `).join("") + `</section>`;

      // Trend card
      const trendContent = history.length === 0
        ? `<p class="small muted">not measured</p>`
        : `<div class="controls">
            ${renderChoice("Range", RANGES, range)}
            ${renderChoice("View", VIEWS, view)}
          </div>
          ${view === "chart" ? renderChart(history, series) : renderTrendTable(history, series)}
          <p class="small muted" style="margin:0.75rem 0 0">${fmtInt(history.length)} measured commit${history.length === 1 ? "" : "s"} of main since <span class="mono">${esc(String(history[0].commit || "").slice(0, 7))}</span> (${esc(history[0].date || "")}).</p>`;

      // Documents card rows (plain, readable files only; locked/empty noted quietly below)
      const readable = readableCount(v);
      const rawReadable = v.raw_check_readable ?? (readable + (v.excluded_broken || 0));
      const valReadable = val ? readableCount(val) : null;
      const sandboxCount = v.buckets?.sandbox_os_io ?? 0;
      const nonSandboxDenom = Math.max(0, readable - sandboxCount);
      const excludedCount = Math.max(0, (v.total || 0) - readable);
      const REASON_LABELS = [
        ["broken_syntax", "broken source"],
        ["missing_external_ref", "external ref"],
        ["win32_declare_only", "win32-only"],
        ["compiled_stub", "compiled stub"],
        ["unsupported_cp0", "ambiguous cp0"]
      ];
      const byReason = v.excluded_by_reason || {};
      const reasonParts = [];
      for (const [key, label] of REASON_LABELS) {
        if (byReason[key]) reasonParts.push(`${fmtInt(byReason[key])} ${label}`);
      }
      const excludedParts = [];
      const viewLocked = v.view_locked ?? v.protected ?? 0;
      const emptyCount = v.no_std_module ?? Math.max(0, (v.unlocked || 0) - (v.unlocked_non_empty || v.unlocked || 0));
      const damagedExcluded = v.damaged_host_fail ?? v.damaged ?? 0;
      if (emptyCount) excludedParts.push(`${fmtInt(emptyCount)} empty`);
      if (damagedExcluded) excludedParts.push(`${fmtInt(damagedExcluded)} damaged`);
      for (const part of reasonParts) excludedParts.push(part);
      const infoParts = [];
      if (viewLocked) infoParts.push(`${fmtInt(viewLocked)} view-locked`);
      if (v.check_host_timeouts) infoParts.push(`${fmtInt(v.check_host_timeouts)} timed out (counted as fail)`);
      for (const part of excludedParts) infoParts.push(part);

      const docRows = [
        {
          name: "Visible files with readable code",
          hint: target === "all" ? " (Word + Excel + VBA files)" : ` (${dsInfo.name})`,
          standalone: [v.check_standalone_pass_readable ?? v.check_standalone_pass ?? v.pass_count ?? 0, readable],
          host: [v.pass_count || 0, readable],
          count: readable
        }
      ];
      if ((v.excluded_broken || 0) > 0 && rawReadable > readable) {
        docRows.push({
          name: "Visible raw (before exclusions)",
          hint: ` (includes ${fmtInt(v.excluded_broken)} excluded broken/external files)`,
          standalone: [v.check_standalone_pass_raw ?? v.check_standalone_pass ?? v.pass_count ?? 0, rawReadable],
          host: [v.pass_count || 0, rawReadable],
          count: rawReadable
        });
      }
      if (sandboxCount > 0 && nonSandboxDenom > 0) {
        docRows.push({
          name: "Excluding sandbox refusals",
          hint: ` (excludes ${fmtInt(sandboxCount)} files using disk or shell calls)`,
          standalone: null,
          host: [v.pass_count || 0, nonSandboxDenom],
          count: nonSandboxDenom
        });
      }
      if (val && valReadable > 0) {
        docRows.push({
          name: "Blind validation split (unfiltered)",
          hint: " (unopened aggregate only, zero manual exclusions)",
          standalone: [val.check_standalone_pass ?? val.pass_count ?? 0, valReadable],
          host: [val.pass_count || 0, valReadable],
          count: valReadable
        });
      }

      const docsTableHtml = `<div class="table-scroll"><table class="tabular">
        <thead><tr>
          <th>Which files</th>
          <th class="num">Without Office types</th>
          <th class="num">Compiles cleanly</th>
          <th class="num">Files</th>
        </tr></thead>
        <tbody>
          ${docRows.map(r => `<tr>
            <td>${esc(r.name)}<span class="muted">${esc(r.hint)}</span></td>
            <td class="num">${r.standalone ? fmtPct(r.standalone[0], r.standalone[1]) : "–"}</td>
            <td class="num strong">${fmtPct(r.host[0], r.host[1])}</td>
            <td class="num">${fmtInt(r.count)}</td>
          </tr>`).join("")}
        </tbody>
      </table></div>` +
      (infoParts.length > 0
        ? `<p class="small muted" style="margin:0.75rem 0 0">${esc(infoParts.join(" · "))}. ` +
          (excludedCount > 0
            ? `Excluded from denominator: ${fmtInt(excludedCount)} (${esc(excludedParts.join(", "))}).`
            : `All ${fmtInt(v.total || 0)} files included in denominator.`) +
          (viewLocked > 0 ? ` View-locked projects are compiled like Word and Excel, so they remain in the denominator.` : ``) +
          `</p>`
        : "");

      // Symptoms card (focus on readable failures only — drop password-locked/empty noise)
      const activeBlockers = blockers.filter(b => (b.bucket || "fixable_vba_or_host") !== "protected_or_empty_or_damaged");
      const readableFailTotal = Math.max(0, readable - (v.pass_count || 0));
      const maxBar = Math.max(1, ...activeBlockers.map(b => b.count || 0));
      const phasesHtml = BUCKET_META.map(bm => {
        const list = activeBlockers.filter(b => (b.bucket || "fixable_vba_or_host") === bm.key);
        const bucketSum = (v.buckets && v.buckets[bm.key] != null) ? v.buckets[bm.key] : list.reduce((a, b) => a + b.count, 0);
        if (bucketSum === 0 && list.length === 0) return "";
        const shown = list.slice(0, KEEP_PER_BUCKET);
        return `<section class="stack-2">
          <div class="phase-head">
            <h4>${esc(bm.title)}</h4>
            <span class="small muted tabular">${fmtInt(bucketSum)}</span>
          </div>
          <p class="small muted" style="margin:0">${esc(bm.hint)}</p>
          ${renderRankBars(shown, maxBar, Math.max(readableFailTotal, bucketSum), bm.cls, false)}
          ${list.length > KEEP_PER_BUCKET ? `<details class="more"><summary>All ${list.length} blockers</summary>${renderRankBars(list, maxBar, Math.max(readableFailTotal, bucketSum), bm.cls, false)}</details>` : ""}
        </section>`;
      }).join("");

      const xl = suiteStatus(conf.excel_vba71);
      const vbs = suiteStatus(conf.vbscript);
      const probes = suiteStatus(conf.probes);
      const wordScenarios = suiteStatus(conf.word_scenarios);
      const excelScenarios = suiteStatus(conf.excel_scenarios);
      const fileioScenarios = suiteStatus(conf.fileio_scenarios);

      const symptomsHtml = `<div class="two-col">
        <div class="stack-4">
          <div>
            <h3 class="sec-title">Why readable files fail</h3>
            <p class="small muted" style="margin:0">${fmtInt(readableFailTotal)} failing out of ${fmtInt(readable)} readable files.</p>
          </div>
          ${phasesHtml || `<p class="small muted">No failing files.</p>`}
        </div>
        <div class="stack-6">
          <section class="stack-2">
            <h3 class="sec-title">Top blockers ranked by file count</h3>
            <p class="small muted" style="margin:0">${fmtInt(activeBlockers.length)} leading failure messages across readable files.</p>
            ${renderRankBars(activeBlockers.slice(0, 12), maxBar, Math.max(1, readableFailTotal), "", true)}
          </section>
          <section class="stack-2">
            <h3 class="sec-title">Microsoft reference conformance</h3>
            <table class="tabular">
              <thead><tr><th>Suite</th><th class="num">Pass</th><th class="num">Diffs</th></tr></thead>
              <tbody>
                <tr><td>Excel VBA 7.1 (64-bit)</td><td class="num ${xl.cls}">${esc(xl.label)}</td><td class="num">${esc(xl.diffs)}</td></tr>
                <tr><td>VBScript (cscript.exe)</td><td class="num ${vbs.cls}">${esc(vbs.label)}</td><td class="num">${esc(vbs.diffs)}</td></tr>
                <tr><td>VBA quirk probes</td><td class="num ${probes.cls}">${esc(probes.label)}</td><td class="num">${esc(probes.diffs)}</td></tr>
                <tr><td>Word editing scenarios</td><td class="num ${wordScenarios.cls}">${esc(wordScenarios.label)}</td><td class="num">${esc(wordScenarios.diffs)}</td></tr>
                <tr><td>Excel editing scenarios</td><td class="num ${excelScenarios.cls}">${esc(excelScenarios.label)}</td><td class="num">${esc(excelScenarios.diffs)}</td></tr>
                <tr><td>Excel File I/O scenarios</td><td class="num ${fileioScenarios.cls}">${esc(fileioScenarios.label)}</td><td class="num">${esc(fileioScenarios.diffs)}</td></tr>
              </tbody>
            </table>
          </section>
        </div>
      </div>`;

      // Holdout card
      const holdoutHtml = holdout && holdout.total > 0
        ? `<table class="tabular"><thead><tr><th>Which files</th><th class="num">Unlocked inspect</th><th class="num">Host check</th><th class="num">Files</th></tr></thead>
           <tbody><tr><td>Holdout files (aggregate only)</td><td class="num">${holdout.unlocked ? fmtPct(holdout.inspect_ok || 0, holdout.unlocked) : "–"}</td><td class="num strong">${fmtPct(holdout.pass_count || 0, holdout.total || 0)}</td><td class="num">${fmtInt(holdout.total || 0)}</td></tr></tbody></table>`
        : `<p class="small muted" style="margin:0">not measured — holdout stays unopened during development</p>`;

      // Speed card
      const speedHtml = benchmarks.length === 0
        ? `<p class="small muted" style="margin:0">not measured</p>`
        : `<div class="table-scroll"><table class="tabular">
            <thead><tr>
              <th>Workload (Windows 11, paired ABBA)</th>
              <th class="num">Excel VBA 7.1</th>
              <th class="num">VM (vb run)</th>
              <th class="num">Native AOT (vb build)</th>
            </tr></thead>
            <tbody>
              ${benchmarks.map(b => `<tr>
                <td>${esc(b.name)}</td>
                <td class="num muted">${esc(b.excel_ms)}</td>
                <td class="num">${esc(b.vm_speedup)}</td>
                <td class="num strong good">${esc(b.native_speedup)}</td>
              </tr>`).join("")}
            </tbody>
          </table></div>`;

      const partCard = (title, helpText, bodyHtml) => `
        <section class="card">
          <div class="part-head">
            <h2>${esc(title)}</h2>
            ${help ? `<p class="part-help">${esc(helpText)}</p>` : ""}
          </div>
          <div class="part-body tabular">${bodyHtml}</div>
        </section>`;

      const root = document.getElementById("app");
      root.innerHTML = `
        <header class="topbar">
          ${renderChoice("Target", TARGETS, target)}
          <p class="measured">${measuredHtml}</p>
          <button type="button" class="help-btn" id="help-btn" aria-label="Explain this page" aria-pressed="${help ? "true" : "false"}">?</button>
        </header>
        ${aboutHtml}
        ${kpiHtml}
        ${partCard("Over the commits of main", "Tracks visible pass rates across measured commits of main. Hover any point for exact commit details, or switch to Table for the newest-first log.", trendContent)}
        ${partCard("Documents", "Breakdown of visible and unopened validation counts. Unlocked inspect measures container, OVBA, and codepage decoding; host check applies the official Microsoft type libraries.", docsTableHtml)}
        ${partCard("First symptoms", "Leading failure messages on the visible split, grouped into remaining VBA/host gaps, intentional caps: [] OS I/O refusals, and password-locked or empty files.", symptomsHtml)}
        ${partCard("Holdout set", "Unopened holdout split reserved for final release verification; never inspected during feature work.", holdoutHtml)}
        ${partCard("Speed", "Paired Windows 11 3-way benchmarks comparing desktop Excel VBA 7.1 against Visual Blood's bytecode VM (vb run) and native AOT executables (vb build).", speedHtml)}
      `;

      // Bind segmented controls
      root.querySelectorAll("[data-choice]").forEach(group => {
        const name = group.getAttribute("data-choice");
        group.querySelectorAll("button").forEach(btn => {
          btn.addEventListener("click", () => {
            const val = btn.getAttribute("data-value");
            if (name === "Target") { state.target = val; setParam("target", val); }
            else if (name === "Range") { state.range = val; setParam("range", val); }
            else if (name === "View") { state.view = val; setParam("view", val); }
            render();
          });
        });
      });

      const helpBtn = document.getElementById("help-btn");
      if (helpBtn) {
        helpBtn.addEventListener("click", () => { state.help = !state.help; render(); });
      }

      // Bind chart crosshair tooltip
      const tt = document.getElementById("chart-tooltip");
      const cross = document.getElementById("chart-crosshair");
      const wrap = root.querySelector(".chart-wrap");
      if (tt && cross && wrap && history.length > 0) {
        const svgEl = wrap.querySelector("svg");
        const W = 920, padL = 44, padR = 165, plotW = W - padL - padR;
        const xAt = (i) => history.length <= 1 ? padL + plotW / 2 : padL + (plotW * i) / (history.length - 1);
        wrap.querySelectorAll(".hover-col").forEach(col => {
          col.addEventListener("mouseenter", () => {
            const i = Number(col.getAttribute("data-idx"));
            const r = history[i];
            if (!r) return;
            const cx = xAt(i);
            cross.setAttribute("x1", cx.toFixed(1));
            cross.setAttribute("x2", cx.toFixed(1));
            cross.setAttribute("visibility", "visible");
            tt.innerHTML = `<p class="tt-head">${esc(r.date || "")} · <span class="mono">${esc(String(r.commit || "").slice(0, 7))}</span></p>` +
              series.map(s => {
                const vNum = s.fn(r);
                return vNum === null ? "" : `<p class="tt-row"><span class="tt-dot" style="background:${s.color}"></span><span>${esc(s.label)}</span><span class="tt-val">${vNum.toFixed(1)}%</span></p>`;
              }).join("") +
              (r.subject ? `<p class="tt-note">${esc(r.subject)}</p>` : "");
            tt.classList.add("open");
            const rect = svgEl.getBoundingClientRect();
            const px = (cx / W) * rect.width;
            const left = px > rect.width * 0.62 ? Math.max(8, px - 230) : Math.min(rect.width - 220, px + 14);
            tt.style.left = `${left}px`;
            tt.style.top = "12px";
          });
        });
        wrap.addEventListener("mouseleave", () => {
          cross.setAttribute("visibility", "hidden");
          tt.classList.remove("open");
        });
      }
    }

    async function refresh() {
      try {
        const res = await fetch("./coverage.json", { cache: "no-store" });
        if (!res.ok) return;
        const next = await res.json();
        if (next && next.schema === 1) {
          state.data = next;
          render();
        }
      } catch {
        // Offline or file:// open — keep embedded snapshot.
      }
    }

    render();
    setInterval(refresh, 60000);
  })();
  </script>
</body>
</html>
"""


def render_html(data: dict) -> str:
    """Render coverage.json into a self-contained dark dashboard HTML page."""
    payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    return HTML_TEMPLATE.replace("__INITIAL_JSON__", payload)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Render Visual Blood coverage dashboard HTML from coverage.json.")
    parser.add_argument("--in", dest="input_path", required=True, help="Path to coverage.json")
    parser.add_argument("--out", dest="output_path", required=True, help="Path to write index.html")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    src = Path(args.input_path)
    dst = Path(args.output_path)
    data = json.loads(src.read_text(encoding="utf-8"))
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(render_html(data), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
