# Launch benchmarks and showcase plan

## TL;DR

Visual Blood is both a serious, production-quality classic Visual Basic engine and a showcase for what [Blood](https://blood-lang.org/) can build.
Every benchmark in the launch video and site follows the same rule as Blood's own `bbench` suite: publish full receipts, show ties and losses, verify exact output parity before recording a timing, and let deadpan accuracy carry the humor.

## Lessons from Blood's launch and community benchmarks

Blood's launch (including Kit Langton's launch video, `blood-lang.org`, and `anomalyco/blood-benchmarks`) highlighted clear patterns in what resonates with systems programmers—and what draws immediate skepticism:

- **What lands immediately:** crisp `Nx` speedups against recognizable incumbents (`bgrep` vs `ripgrep`, `bjq` vs `jq`, `bawk2` vs `mawk`/`gawk`, `json` vs `simdjson`), tiny gzipped WebAssembly modules (25–27% smaller than Rust), sub-second incremental `blood check`, compiler-enforced typed effects (`needs` / `provide`), built-in shrinking property tests, and interactive browser exhibits.
- **What skeptics challenge first:** opaque methodology, hidden thread-count asymmetries (for example 4T vs 1T without labeling), missing ties or losses, and synthetic-only microbenchmarks that don't reflect real execution semantics.
- **How Visual Blood answers both:** pair every headline speedup with exact environment metadata, ABBA interleaving, a mandatory SHA-256 + `VarType` parity gate, and published raw JSON receipts—including workloads where Microsoft VBA or another engine ties or wins.

## Humor integrated from day one

The humor is deadpan, verifiable, and built into the real tooling rather than bolted onto marketing copy: treating 1998 Visual Basic with the exact same systems-engineering rigor used for `ripgrep` and `simdjson`.

| Showcase element | What it demonstrates | When it becomes measurable |
|---|---|---|
| **100% Faithfully Cursed scorecard** | Side-by-side table of real Microsoft Excel 7.1 vs Visual Blood agreeing on every classic VBA quirk (`True = -1`, banker's rounding `CInt(2.5) = 2` vs `CInt(3.5) = 4`, `Null + 1 = Null`, `Call Inc((n))` discarding `ByRef`, `2000 * 365` overflowing a `Long` target with Error 6, negative lower bounds `Dim a(-2 To 3)`). | R01 + P07 |
| **Visual Basic vs Python** | Running an identical algorithm in classic `.bas` source on Visual Blood against CPython 3.13 (plus Node.js, Ruby and LibreOffice Basic where available), with verified identical checksums. | P04 / R02 |
| **Time to `Debug.Print "Hello"`** | Cold process startup, peak RSS, and install footprint of `vb run hello.bas` versus launching desktop Microsoft Excel to execute the same module. Labeled explicitly as cold-start and footprint, separate from warm VM speed. | P03 / R02 |
| **4 GB Office suite vs tiny WASM** | Comparing installed disk footprint against a gzipped `wasm32-unknown-unknown` build of `pkg/engine` while proving identical `VarType` + value outputs across all twelve VBA probes. | P06 / P07 |
| **Zero-trust `caps: []` sandbox vs modal dialog hang** | Running an infinite loop under `On Error Resume Next`: Excel wedges until killed; Visual Blood hits its instruction budget in milliseconds inside a `caps: []` Blood package and exits cleanly with status 5 and zero filesystem or network access. | P06 |
| **Retro Win98 `MsgBox` in Blood `pkg/ui` and WASM** | A small GPU-rendered native Windows 98 dialog (`pkg/ui`) and browser WASM playground running real VBA with live microsecond timings and a `VarType` inspector—zero ActiveX required. | Post-P07 demo |

## Planned launch-video benchmark lineup

No number is claimed until measured with raw receipts. Every benchmark keeps process startup, compilation, and warm execution in separate columns, and requires an exact parity match before computing any ratio.

### Track 1: Primary apples-to-apples (same Windows host)

Candidate: native Windows x86-64 release build of Visual Blood (`blood v0.0.21`).
Reference: 64-bit desktop Microsoft Excel VBA 7.1 (`16.0.20729+`, `VBE7.DLL`) on the same Windows machine, timed inside Excel with `QueryPerformanceCounter`.

| Workload | Source milestone | What it stresses | Parity gate |
|---|---|---|---|
| `fib_recursive` (`Fibonacci(20)` × rounds) | P04 / R02 | Procedure call overhead, frame allocation, typed `Long` math | Exact `Long` checksum (`676500` for 100 rounds) |
| `long_loop_sum` (`For i = 1 To N`) | P04 / R02 | Tight unboxed `Long` register loop dispatch and branch speed | Exact `Long` checksum and iteration count |
| `variant_coercion_mix` | P05 | Tagged `Variant` dispatch, banker's rounding (`CInt`), `Null`/`Empty` rules | Exact `VarType` + value hash |
| `string_utf16_churn` | P05 | String pool ownership, `&`, `Left$`, `Mid$`, `Right$`, `Len` | Exact UTF-16 byte digest and length |
| `array_byref_error_loop` | P06 | Explicit lower-bound array indexing, `ByRef` updates, `On Error Resume Next` + `Err.Clear` | Exact final array hash + error counts |
| `word_range_edits` | P10 | Host boundary dispatch, `ActiveDocument.Range`, `Font.Bold` (separate from pure compute) | Normalized UTF-16 text + per-char bold state |

### Track 2: Cross-engine & cross-language comparisons (clearly labeled)

All rivals run single-threaded on the same machine, with ABBA interleaving and stdout/checksum SHA-256 verification.

| Rival | Why it is interesting | Guardrail |
|---|---|---|
| **Microsoft Excel VBA 7.1** (Windows x64) | The canonical reference engine. | Same Windows host only; never divide Linux times by Windows times. |
| **CalcVBA** (Rust, Linux/Windows) | Open-source prior art in Rust; clean Blood-vs-Rust interpreter comparison on identical `.bas` input. | Pin exact CalcVBA commit and release build flags (`--release`). |
| **LibreOffice Basic** (Linux/Windows) | Widely deployed open-source Basic engine. | Record exact LibreOffice version and macro invocation overhead separately. |
| **CPython 3.13 / Node.js / Ruby** (Linux/Windows) | Deadpan showcase: classic 1998 Visual Basic syntax outperforming mainstream modern scripting runtimes on identical algorithms. | Explicitly labeled as cross-language comparison, never mixed into VBA compatibility scores. |
| **Visual Blood WASM (Node / browser)** | Shows portable WebAssembly speed and gzipped module size vs native. | Record engine (V8/SpiderMonkey/Wasmtime) and exact gzipped byte count. |

### Track 3: Blood language receipts (engineering showcase)

Captured alongside the interpreter benchmarks to highlight why Blood is a strong host language for an embeddable VM:

1. **Zero ambient IO by construction:** `pkg/engine/package.blood` declares `caps: []`; any accidental filesystem, network, clock, or stdio call inside the compiler or VM is a compile-time error.
2. **Typed register VM speed without `unsafe`:** measure pure-safe Blood register dispatch against C/Rust/VBA baselines, recording `blood profile --alloc` to verify zero hot-loop heap allocations.
3. **Incremental developer loop:** measure warm `blood check` and affected-only `blood test` latency on the Visual Blood workspace.
4. **Automated defect finding:** include at least one recorded `std.Tape` property-test shrinking trace (e.g., an overflowing `Integer` or banker's-rounding boundary) and one `pkg/verify` bytecode-verifier proof.

## Publishing and receipt standards

- Store portable benchmark cases in `bench/cases/` and platform harnesses in `tools/bench/`.
- Never divide timings across different operating systems or machines.
- Reject any sample whose checksum or `VarType` disagrees with the reference.
- Report median, IQR, 95% paired bootstrap confidence interval, and explicit `Tie` / `Inconclusive` verdicts using a 5% practical equivalence band.
- Keep raw captures and machine-identifying paths out of public exports; publish sanitized receipts only after reviewing every diff under [the public export procedure](PUBLIC_SYNC.md).
