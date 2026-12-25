# Launch benchmarks and showcase plan

## TL;DR

Visual Blood is both a serious, production-quality classic Visual Basic engine and a showcase for what [Blood](https://blood-lang.org/) can build.
Every benchmark in the launch video and site follows the same rule as Blood's own `bbench` suite: publish full receipts, show ties and losses, verify exact output parity before recording a timing, and let deadpan accuracy carry the humor.

## Lessons from Blood's launch video and community benchmarks

Direct analysis of Kit Langton's official 3m 43s Blood launch video (`x.com/kitlangton/status/2135472599459320165`, also embedded in `anomalyco/blood/README.md`), `blood-lang.org`, and community reactions (`anomalyco/blood-benchmarks`, HN/Reddit/YouTube):

- **The exact structure and comedic rhythm that worked:**
  1. *Deadpan opener:* The Shining elevator doors open to a tiny red mascot in a Santa hat; bass-drop title reveal (`BLOOOOD`), immediately followed by *"First, some numbers."*
  2. *Rapid-fire benchmark hits with giant red-on-black serif multipliers:* terminal engine (`60% faster than libghostty-vt`), compression (`40% faster than libdeflate`, smaller output), streaming JSON (`~20% faster than simdjson`), grep (`1.52× as fast as ripgrep`), 1 Billion Row Challenge (`0.79 s` vs Rust `fast_1brc` `1.15 s` *"with no unsafe code"*), and OpenCode TUI (`>100 MB` Bun vs `5 MB` Blood, `25× faster`, `20× less memory`).
  3. *The absurd-but-true closer to the numbers beat:* *"And for Blood's Game Boy Advance emulator, because why not, the executable is smaller than its own icon"* (`562,848 bytes` vs `575,676 bytes`).
  4. *Immediate self-aware honesty:* *"Take them with a grain of salt, as you would any benchmark. The point is Blood is quite fast, light on memory, and apps written in Blood are confusingly small."*
  5. *Language superpowers shown as concrete visual receipts:* `150 ms` incremental check on 1.5M lines, zero lifetime parameters (smashing `<'a>` on Rust's `fn longest`), `needs { Clock }` fixed-noon pure test, and `39,648`-state model checker catching `7/7` deliberately injected bugs.
  6. *The meta callout & closer:* Kit literally describes Blood's headless video engine as *"After Effects, Houdini, Final Cut Pro, Blender, and **Microsoft Excel**"* and closes on *"May 2027 be the year of the Blood rewrite."*
- **What skeptics challenge first:** opaque methodology, hidden thread-count asymmetries (for example 4T vs 1T without labeling), missing ties or losses, and synthetic-only microbenchmarks that don't reflect real execution semantics.
- **How Visual Blood answers both:** riff directly on Kit's *"Year of the Blood Rewrite"* and *"Microsoft Excel"* jokes with the exact same crisp deadpan pacing, while pairing every headline number with exact environment metadata, ABBA interleaving, a mandatory SHA-256 + `VarType` parity gate, and published raw JSON receipts—including ties and losses.

## Humor integrated from day one

The humor is deadpan, verifiable, and built into the real tooling rather than bolted onto marketing copy: treating 1998 Visual Basic with the exact same systems-engineering rigor used for `ripgrep` and `simdjson`.

| Showcase element | What it demonstrates | When it becomes measurable |
|---|---|---|
| **100% Faithfully Cursed scorecard** | Side-by-side table of real Microsoft Excel 7.1 vs Visual Blood agreeing on every classic VBA quirk (`True = -1`, banker's rounding `CInt(2.5) = 2` vs `CInt(3.5) = 4`, `Null + 1 = Null`, `Call Inc((n))` discarding `ByRef`, `2000 * 365` overflowing a `Long` target with Error 6, negative lower bounds `Dim a(-2 To 3)`). | R01 + P07 |
| **Visual Basic vs Python** | Running an identical algorithm in classic `.bas` source on Visual Blood against CPython 3.13 (plus Node.js, Ruby and LibreOffice Basic where available), with verified identical checksums. | P04 / R02 |
| **`vbgrep.bas` ("because why not")** | Direct riff on Blood's `bgrep` vs `ripgrep` headline: a ~20-line classic Visual Basic script using standard `InStr` to count matches across a 50 MB log file (`log50m.txt`), passed explicitly via a read-only input buffer (`caps: []` intact), benchmarked honestly with SHA-256 parity against Python, GNU `grep -F`, Excel VBA, and `ripgrep`. | Post-P07 showcase |
| **Visual Blood 98 Desktop (WASM + native `vb98.exe`)** | Retro Windows 98 desktop imbued with Blood's crimson/halftone theme and subtle 16-bit pixel blood-dripping titlebars, running authentic `.bas` games (`Snake.bas`, `Minesweeper.bas`, `Raycaster3D.bas`, `vbgrep.bas`) inside `vb98.wasm` (0 host imports) and native D3D12 `vb98.exe`. **Launch-video audio cue (scary startup warp):** open the desktop boot reveal with the Microsoft Windows 95 Startup Sound (`https://www.youtube.com/watch?v=miZHa7ZC6Z0`) starting bright and nostalgic, then **gradually slowing down, detuning out of pitch, and melting into a dark discordant vampiric chord** as the crimson blood drips roll down and the pixelated vampiric serif `Visual <blood drop> Blood` logo appears (can be rendered either via pitch/tempo warp or synthesized cleanly in Blood `pkg/audio` as a Content-ID-safe homage). **Launch-video voiceover:** ElevenLabs voice `Tj9l48J9AJbry5yCP5eW` (`https://elevenlabs.io/voices/Tj9l48J9AJbry5yCP5eW`) using **Multilingual v2** (`eleven_multilingual_v2`) to preserve its accent. | Post-P07 demo |
| **Time to `Debug.Print "Hello"`** | Cold process startup, peak RSS, and install footprint of `vb run hello.bas` versus launching desktop Microsoft Excel to execute the same module. Labeled explicitly as cold-start and footprint, separate from warm VM speed. | P03 / R02 |
| **Smaller than Excel's own icon / splash screen** | Direct callback to Blood's GBA-emulator-smaller-than-its-icon gag: compare Visual Blood's native binary and gzipped `wasm32` size against a blank `.xlsm`, an Office app icon, and a 4 GB Microsoft Office installation—while proving identical `VarType` + value outputs across all twelve VBA probes. | P06 / P07 |
| **Injected bugs caught by verifier & `std.Tape`** | Direct callback to Blood's *"39,648 states, 7 injected bugs, all 7 caught"*: deliberately inject malformed bytecode (bad register bank, bad jump, missing return, bad constant ID) and VBA overflow/rounding edge cases and show every one caught deterministically before VM dispatch. | P03 / P05 |
| **Zero-trust `caps: []` sandbox vs modal dialog hang** | Running an infinite loop under `On Error Resume Next`: Excel wedges until killed; Visual Blood hits its instruction budget in milliseconds inside a `caps: []` Blood package and exits cleanly with status 5 and zero filesystem or network access. | P06 |
| **Retro Win98 `MsgBox` in Blood `pkg/ui` and WASM** | A small GPU-rendered native Windows 98 dialog (`pkg/ui`) and browser WASM playground running real VBA with live microsecond timings and a `VarType` inspector—zero ActiveX required. | Post-P07 demo |

## Planned launch-video benchmark lineup

No number is claimed until measured with raw receipts. Only the results under Track 1 are measured on Windows. Every benchmark keeps process startup, compilation, and warm execution in separate columns, and requires an exact parity match before computing any ratio.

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

Results so far, from two sessions on one Windows laptop. [PERFORMANCE.md](PERFORMANCE.md#results-on-windows) has the method, the intervals and what the numbers do not show.

| Workload | Excel VBA 7.1 | `vb.exe`, start and compile included | Excel / `vb.exe` |
|---|---:|---:|---:|
| `fib_recursive`, 300 rounds | 255 and 253 ms | 205 and 207 ms | 1.24 and 1.23 |
| `long_loop_sum`, 4 batches | 638 and 636 ms | 512 and 511 ms | 1.26 and 1.25 |
| `class_collection`, 200,000 objects | 1,700 and 1,729 ms | 1,080 and 1,088 ms | 1.58 and 1.59 |
| `vbgrep`, 100 searches of a 50 MB log | 3,182 and 3,182 ms | 258 and 256 ms | 12.36 and 12.46 |
| `source_search`, 60 searches for `pub fn` in 48 MB | 2,083 and 2,086 ms | 282 and 280 ms | 7.42 and 7.48 |
| `text_transforms`, 100 rounds | 326 and 333 ms | 311 and 314 ms | 1.05 and 1.07, no verdict: too close to a tie |
| `array_byref`, 4,000 rounds | 304 and 303 ms | 394 and 397 ms | **0.77 and 0.76, Excel is faster** |
| Cold start of `hello.bas` | 616 and 621 ms | 19.9 and 20.2 ms | 31.1 and 31.1 |
| Peak memory of that start | 179 and 180 MiB | 5.2 MiB | |
| Program file | 82,608,880 bytes, `EXCEL.EXE` alone | 1,740,288 bytes | |

`text_transforms` stands for `string_utf16_churn`, and `array_byref` for `array_byref_error_loop`. `variant_coercion_mix` and `word_range_edits` have not been timed on Windows. A video that shows the wins has to show the loss too, and must not call the text functions a win.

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

1. **Zero ambient IO by construction:** `pkg/runtime/package.blood` declares `caps: []`; any accidental filesystem, network, clock, or stdio call inside the compiler or VM is a compile-time error.
2. **Typed register VM speed without `unsafe`:** measure pure-safe Blood register dispatch against C/Rust/VBA baselines, recording `blood profile --alloc` to verify zero hot-loop heap allocations.
3. **Incremental developer loop:** measure warm `blood check` and affected-only `blood test` latency on the Visual Blood workspace.
4. **Automated defect finding:** include at least one recorded `std.Tape` property-test shrinking trace (e.g., an overflowing `Integer` or banker's-rounding boundary) and one `pkg/verify` bytecode-verifier proof.

## Publishing and receipt standards

- Store portable benchmark cases in `bench/cases/` and platform harnesses in `tools/bench/`.
- Never divide timings across different operating systems or machines.
- Reject any sample whose checksum or `VarType` disagrees with the reference.
- Report median, IQR, 95% paired bootstrap confidence interval, and explicit `Tie` / `Inconclusive` verdicts using a 5% practical equivalence band.
- Keep raw captures and machine-identifying paths out of public exports; publish sanitized receipts only after reviewing every diff under [the public export procedure](PUBLIC_SYNC.md).
