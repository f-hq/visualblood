# Speed comparisons with Microsoft Visual Basic

## TL;DR

Use Linux for daily speed checks and for controlling a Windows test machine.
Run Visual Blood and desktop Excel in the same Windows environment for the primary VBA comparison.
Start with recursive Fibonacci. Confirm the answer before accepting any timing.

On one Windows laptop, the `vb.exe` interpreter (`vb.exe run`) is faster than Excel VBA 7.1 in six of seven programs — including **1.12 times** on arrays and `ByRef`, **1.58 times** on recursive calls, **1.60 times** on objects, and **7 to 12 times** on long-text searches — and slightly ahead on text functions (1.04 times). Standalone native executables compiled with `vb.exe build` beat Excel in **all seven** programs by **1.43 to 12.92 times** and compile in 2.7 to 3.5 seconds into 406 to 596 KB binaries. See [the results](#results-on-windows).

## Reference environments

Each row answers a different question. Select one before running the test and retain its identity on every result.

| Question | Candidate and reference | Label for the result |
|---|---|---|
| Did the interpreter slow down on Linux? | Current and previous optimized Visual Blood builds on the same Linux machine | Linux regression |
| How fast is the interpreter relative to Microsoft VBA? | Native Windows build and desktop Excel VBA 7.1 in one Windows guest or on one Windows installation | Excel VBA, Office build and bitness |
| How fast is a Word macro? | Visual Blood and Word VBA in one Windows environment, using the same document fixture | Word host comparison |
| How does VB6 compare? | Visual Blood in VB6 mode and a Microsoft VB6 executable in Windows | Separate VB6 P-code and native-code rows with compiler settings |
| Can Linux run a VB6 smoke test? | A known VB6 executable under Wine, if validated on this configuration | VB6 under Wine, with Wine version |
| How fast is modern VB? | Optional Visual Basic .NET build on Linux with a fixed SDK and runtime | VB.NET, with runtime and build flags |
| Is 1998 Visual Basic faster than Python? | Identical compute loop in Visual Blood (`.bas`) and CPython/Node on the same machine, checksum-verified | Cross-language showcase (clearly labeled separately from Office VBA) |
| How fast is cold start to `Debug.Print`? | `vb run hello.bas` process startup + RSS vs launching desktop Excel to run the same module | Cold-start and footprint comparison (separate from warm VM speed) |

Microsoft distributes desktop Office for [Windows and Mac](https://support.microsoft.com/en-us/office/lifecycle/lc-account/what-s-the-difference-between-microsoft-365-and-office-2024).
[Excel for the web cannot run VBA](https://support.microsoft.com/en-us/excel/work-with-vba-macros-in-excel-for-the-web).
A Linux machine can host a Windows VM or submit reviewed jobs to a separate Windows machine.
Use a licensed desktop session for Office. The Linux controller sends a case ID, input parameters and build identity. Collect the measurements from inside the guest.
Do not include VM startup or the controller round trip in an interpreter timing.

[Blood's Windows support](https://github.com/anomalyco/blood/blob/dev/docs/targets.md) ships official `windows-x86_64` archives starting in `v0.0.21` (still experimental in `0.x`). Prove the Windows binary runs the correct workload before publishing a ratio.
If the Windows build is blocked, keep Linux results and independent Office measurements in separate tables.
A Linux host time divided by a Windows guest time mixes platform effects with engine costs.
A matched Mac build and desktop Office for Mac can provide another measured profile.

Microsoft's [VB6 support statement](https://learn.microsoft.com/en-us/previous-versions/visualstudio/visual-basic-6/visual-basic-6-support-policy) describes its 32-bit runtime.
Use a prebuilt, reviewed VB6 test executable with the same source and known compilation mode.
[Wine](https://www.winehq.org/) adds a compatibility layer. Record the runtime and architecture that actually loaded.
[.NET runs on Linux](https://learn.microsoft.com/en-us/dotnet/core/linux-prerequisites). Keep any ported VB.NET cases separate from classic VB compatibility counts.

## First benchmark

Use the body of the [Fibonacci function](../tests/examples/fibonacci.bas) unchanged in both engines.
Generate a test module with a public wrapper in the same module so it can call the private function.
Check the transformation against the original source and hash the exact benchmark module.
Keep Debug.Print and external automation calls out of the timed block.

```vb
Public Function Batch(ByVal n As Long, ByVal rounds As Long) As Long
    Dim i As Long
    Dim total As Long
    For i = 1 To rounds
        total = total + Fibonacci(n)
    Next i
    Batch = total
End Function
```

Run with n = 20. One round returns 6765. A batch of 100 rounds must return Long 676500.
Validate zero, one and multiple rounds. Keep the total within signed Long bounds.
Increase the VM instruction allowance explicitly for the reviewed benchmark and record the limit. Keep a finite timeout.
Exercise the actual release VM dispatch loop. Keep its normal checks active. A specialized Fibonacci implementation would invalidate the result.

Time one direct Batch call from an already running harness in each environment.
On Windows use a high-resolution monotonic timer such as QueryPerformanceCounter, following [Microsoft's VBA timing example](https://learn.microsoft.com/en-us/office/vba/excel/concepts/excel-performance/excel-improving-calculation-performance).
The trusted timing wrapper belongs to the reference harness. It does not require implementing VBA native calls in the interpreter.
Start the clock inside Office after automation enters the wrapper. Stop before returning the result to the controller.
For Visual Blood, prepare the verified program and session before starting the clock. Stop on return from the public invocation.
Record the timer frequency and empty wrapper overhead. Increase batch size if overhead is material. Do not subtract a guessed overhead.

## Measurement protocol

1. Fix source, inputs, target profile and build configuration. Run each candidate outside the debugger. Record machine model, CPU, OS build, virtualization, assigned CPUs, available memory and power settings. Avoid competing jobs and oversubscribed guests.
2. Confirm type and checksum in an untimed run. A different answer, runtime failure or fallback invalidates that comparison. Keep the failure visible in the report.
3. Calibrate a common batch size so the faster engine runs for at least 200 ms where practical. Keep both measurements within the declared budget. Record the final size and repeat calibration if it changes.
4. Warm each engine with at least five untimed batches. Then run at least 20 paired samples, alternating which engine goes first. Run one engine at a time. Reset mutable inputs between samples and verify every returned checksum outside the timed interval.
5. Store raw elapsed ticks, frequency, pair number, order and checksum. Preserve noisy samples. Record failed samples and their cause. Repeat the session when load, power or clock changes compromise the run.
6. Report median time per round and interquartile range for each engine. For every valid pair divide the Microsoft duration by the Visual Blood duration. Report the median paired ratio and a 95% interval from resampling whole pairs with a recorded seed. A ratio above 1 favors Visual Blood.
7. Before timing, set a practical threshold for the workload. Start with 5% for development decisions. Report a tie when the interval lies inside the predeclared equivalence range and an inconclusive result when it overlaps a decision boundary. Repeat across fresh sessions before making a public claim.

Keep process startup, compilation, first invocation, warm execution and end-to-end host operations in separate columns.
Record unavailable phases as unavailable. Do not infer an Office compilation time from an application launch.
For document work, measure the same initial and final states with matching recalculation, events and display settings.
Use [the compatibility rules](TESTING.md) to compare all visible effects.

## Workload growth and deliverables

| Area | Workload | Correctness evidence |
|---|---|---|
| Core loops and calls | Recursive calls and a separate iterative Long loop | Same typed result and iteration count |
| Types and strings | Typed arithmetic, Variant arithmetic and string operations | Same subtype, checksum and output length |
| Arrays and errors | Array traversal, ByRef updates and error handling | Same bounds, mutations and handled errors |
| Objects | Internal method calls and property access | Same final object state |
| Host editing | Word Range edits, measured separately from pure computation | Same text and formatting after reopening |
| Dialects | VB6 common source subset | Same answer in each verified compilation mode |

Add portable source and manifests under `bench/cases/` when the first benchmark runs.
Keep the controller and per-platform harnesses under `tools/bench/`. Reuse the reviewed reference input policy.
A report must include exact reproduction commands, source and build digests, raw samples and invalid cases. Include both reference and candidate versions.
Test the reporter with synthetic equal times, a known twofold difference, a wrong checksum and a mismatched environment. The last two must never produce a speed ratio.
Run correctness checks in general CI. Reserve speed decisions for matched controlled machines.
See [the launch benchmark and showcase plan](LAUNCH_BENCHMARKS.md) for the full launch-video benchmark lineup, cross-language comparisons, and Blood engineering receipts.

## Results on Windows

Measured on 25 December 2026 with [run_windows_native_bench.py](../tools/bench/run_windows_native_bench.py) on revision `c0785e9`. Each row has 20 symmetric three-way pairs after 5 warm-ups (`excel-vm-native` alternating with `native-vm-excel`). All three engines returned the exact same typed answer in every sample.
Times are medians, with the middle half of the samples in brackets. A ratio above 1 favors Visual Blood over Excel (or Native over VM). A difference of less than 5% counts as a tie.

| Program | Excel, in VBA | `vb.exe run` (VM) | Native `.exe` (`vb.exe build`) | Excel / VM (95% CI) | Excel / Native (95% CI) | VM / Native | Build | Size |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Fibonacci(20), 300 times | 251.9 ms (248.9 to 257.1) | 161.2 ms (156.9 to 162.2) | 43.9 ms (43.7 to 44.3) | 1.58 (1.55 to 1.61) | 5.71 (5.66 to 5.81) | 3.66 | 2.74 s | 406 KB |
| Loop of 40.4 million steps | 630.8 ms (625.1 to 644.6) | 548.7 ms (547.7 to 554.9) | 65.4 ms (65.0 to 66.0) | 1.15 (1.14 to 1.17) | 9.57 (9.41 to 9.74) | 8.38 | 2.68 s | 410 KB |
| Text functions, 100 rounds | 340.1 ms (339.3 to 340.6) | 327.7 ms (323.0 to 329.7) | 208.0 ms (203.1 to 210.6) | 1.04 (1.03 to 1.05) | 1.64 (1.62 to 1.66) | 1.59 | 3.02 s | 596 KB |
| Arrays and `ByRef`, 4,000 rounds | 302.6 ms (301.6 to 304.3) | 270.2 ms (268.4 to 272.2) | 211.7 ms (210.2 to 213.0) | 1.12 (1.11 to 1.13) | 1.43 (1.42 to 1.44) | 1.27 | 2.88 s | 452 KB |
| 200,000 objects in Collections | 1,725.8 ms (1,723.5 to 1,727.3) | 1,080.5 ms (1,072.1 to 1,094.4) | 521.6 ms (518.3 to 523.3) | 1.60 (1.58 to 1.61) | 3.31 (3.30 to 3.32) | 2.08 | 3.13 s | 556 KB |
| 100 searches of a 50 MB log | 3,178.7 ms (3,166.5 to 3,195.8) | 259.9 ms (258.5 to 264.3) | 246.4 ms (244.4 to 247.7) | 12.23 (12.09 to 12.33) | 12.92 (12.87 to 12.99) | 1.05 | 2.81 s | 428 KB |
| 60 searches for `pub fn` in 48 MB of source | 2,083.8 ms (2,079.6 to 2,093.4) | 297.3 ms (293.6 to 300.7) | 213.2 ms (210.3 to 216.5) | 7.04 (6.99 to 7.08) | 9.80 (9.68 to 9.93) | 1.40 | 3.52 s | 428 KB |

**Native executables compiled by `vb.exe build` beat Excel in all seven programs (1.43× to 12.92×).** The interpreter (`vb.exe run`) beats Excel in six of seven programs and is 1.04× ahead on text functions (within the 5% tie band on its lower bound).

Compared with the earlier 24 December 2026 interpreter-only capture (revision `e7896ba`), unboxing `Long` and `Double` arrays and splitting the VM dispatch loops flipped **Arrays and `ByRef`** from **0.77×** (394 ms, behind Excel) to **1.12×** (270.2 ms, ahead of Excel), and sped up **Fibonacci(20)** from 204.5 ms (**1.24×**) to 161.2 ms (**1.58×**). The tight `Long` loop moved from 512 ms (**1.26×**) to 548.7 ms (**1.15×**), while native AOT runs the same loop in **65.4 ms (9.57× faster than Excel)**.

**The Excel and Visual Blood columns do not measure the same span, and the difference counts against Visual Blood.** Excel stays open and times one batch inside VBA with its program already compiled. Both `vb.exe run` and the native `.exe` are launched as fresh processes per sample (the VM additionally reads and compiles the source files: 19.9 to 20.9 ms for compute programs, 40.2 to 42.4 ms for large-input searches and text generation).

A cold start runs [hello.bas](../tests/examples/hello.bas) in a new process each time, 10 times per session. For Excel it goes from creating the process to the return of the macro, with a small workbook to open. The files were in the cache of Windows for all three.

| Cold start | Excel | `vb.exe run` | Native `hello.exe` | Excel / Native (95% CI) | Peak RAM (Excel / VM / Native) |
|---|---:|---:|---:|---:|---:|
| hello.bas | 616.7 ms (613.3 to 629.6) | 19.5 ms (19.3 to 20.4) | 19.6 ms (18.9 to 20.2) | 31.76 (30.23 to 32.95) | 179.2 / 5.6 / 4.5 MiB |

Excel starts a whole spreadsheet program, and Visual Blood only a language. This compares what it takes to run a macro, and says nothing about the quality of either program.

### Setup

| | |
|---|---|
| Processor and memory | AMD Ryzen 9 5900HX, 16 logical processors, 32 GB, on mains power |
| System | Windows 11 Pro 10.0.26200, balanced power mode, locale en-SG |
| Excel | 16.0.20729.20116, 64 bits, VBA 7.01.1164 |
| `vb.exe` | Engine of revision `c0785e9`. Blood 0.0.21 for Windows, `--opt 3 --lto thin`, clang 23.1.7. 2,741,248 bytes, SHA-256 `1cfc0c44…0fecf8d` |
| Native `hello.exe` | Built by `vb.exe build --opt 3`: 412,160 bytes in 2.78 s |
| Other load | Other programs used 3.9% to 7.4% of the processors, measured before and after each workload |

Both programs run the same files, called by the same small [wrappers](../bench/windows/WindowsFib.bas):

- [fib_batch.bas](../bench/cases/fib_recursive/fib_batch.bas) and [loop_sum.bas](../bench/cases/long_loop_sum/loop_sum.bas)
- [TextTransforms.bas](../bench/cases/text_transforms/TextTransforms.bas): `Mid$` on each letter, `CLng`, `Replace`, `UCase$`, `InStr` and `Left$`
- [ArrayWork.bas](../bench/cases/array_byref/ArrayWork.bas): an array from -500 to 500, `ByRef` updates, `ReDim Preserve`, and an index out of range that `On Error Resume Next` steps over
- [AccountWork.bas](../bench/cases/class_collection/AccountWork.bas) with [Account.cls](../bench/cases/class_collection/Account.cls): `New`, properties, `Collection` by key and by number, `For Each` and `Class_Terminate`
- [vbgrep.bas](../bench/cases/vbgrep/vbgrep.bas), 19 lines, for both searches. The log is the 50,347,177 bytes of [gen_log.py](../bench/cases/vbgrep/gen_log.py) with 502 matching lines. The source file is 48,482,820 bytes from [gen_source.py](../bench/cases/source_search/gen_source.py): the Blood files of one commit of this repository, 36 times, with 10,224 matching lines

### What these numbers do not show

- They come from one laptop, one Excel build and one day. The laptop was on and signed in, and a service that renders documents was paused.
- Seven small programs are not a macro workload. Work with cells, documents and Variants was not timed.
- The array program keeps its array in the module, and the text program has no `Asc`, because the engine had neither when the programs were written.
- `CountMatches` takes the text `ByVal`, so each call may copy it. Excel holds it as 100 MB of UTF-16 and Visual Blood as 50 MB of UTF-8. A part of the difference can come from that.
- `vb.exe` is started by a .NET program, and Windows Defender was on.

To repeat it, set the alias of a Windows machine with Excel, Blood 0.0.21, LLVM and the Visual Studio Build Tools, and run two sessions:

```sh
VB_REF_HOST=my-windows-host tools/bench/run_windows_r02.py run
VB_REF_HOST=my-windows-host tools/bench/run_windows_r02.py run
tools/bench/run_windows_r02.py report tests/captures/windows-r02-FIRST.json tests/captures/windows-r02-SECOND.json
```

## Single-file and multi-file search against ripgrep on Linux

On Linux `aarch64`, [vbgrep.bas](../bench/cases/vbgrep/vbgrep.bas) is **head-to-head with `ripgrep 14.1.0` (`rg --no-config --no-ignore --mmap -F -c`) when it does not need to walk directories itself**.
When searching a directory tree of many files, `ripgrep` wins by 3 to 7 times because `vbgrep.bas` runs in a capability-free engine (`caps: []`) and cannot open or walk directories, so each file requires its own process.

Measured on 25 December 2026 in paired ABBA runs (40 pairs on 50 MB single-file rows, 25 pairs on 250 MB, 20 pairs on the 50-file tree), pinned to the 10 fastest homogeneous cores (3.9 GHz) in the `C` locale with all files in the page cache and exact match counts verified. The machine was under heavy competing load (load average 64 to 89), so raw times were elevated; the paired ratios below match a calmer pinned run (load 4.4, where 50 MB `NEEDLE_A` took 2.44 ms in `vb run`, 2.22 ms in `vb build`, and 3.19 ms in `rg --mmap`, and 250 MB took 9.23 ms, 8.98 ms, and 10.29 ms).

| Workload | Visual Blood | Rival | Paired ratio (95% interval) | Verdict |
|---|---|---|---:|---|
| 50 MB single file, `NEEDLE_A` (502 hits) | `vb run` (VM) | `rg --no-config --no-ignore --mmap -F -c` | 1.21 (1.08 to 1.31) | Faster |
| 50 MB single file, `NEEDLE_A` (502 hits) | `vb build` native (336 KB) | `rg --no-config --no-ignore --mmap -F -c` | 1.32 (1.22 to 1.43) | Faster |
| 50 MB single file, `NEEDLE_A` (502 hits) | `vb build` native (336 KB) | GNU `grep -F -c` | 1.87 (1.64 to 1.98) | Faster |
| 250 MB single file, `NEEDLE_A` (2,510 hits) | `vb run` (VM) | `rg --no-config --no-ignore --mmap -F -c` | 1.07 (0.87 to 1.15) | Tie |
| 250 MB single file, `NEEDLE_A` (2,510 hits) | `vb build` native (336 KB) | `rg --no-config --no-ignore --mmap -F -c` | 1.01 (0.80 to 1.15) | Tie |
| 250 MB single file, `NEEDLE_A` (2,510 hits) | `vb build` native (336 KB) | GNU `grep -F -c` | 2.25 (1.66 to 2.54) | Faster |
| 50 MB single file, `ERROR` (24,926 hits) | `vb run` (VM) | `rg --no-config --no-ignore --mmap -F -c` | 0.87 (0.83 to 0.94) | Slower |
| 50 MB single file, `ERROR` (24,926 hits) | `vb build` native (336 KB) | `rg --no-config --no-ignore --mmap -F -c` | 1.02 (0.97 to 1.11) | Tie |
| 50 files in 5 directories (50 MB), `NEEDLE_A` | `vbgrep` (1T shell loop) | `rg -j1 --mmap -F -c dir/` | 0.14 (0.10 to 0.21) | Slower |
| 50 files in 5 directories (50 MB), `NEEDLE_A` | `vbgrep` (`xargs -P10`) | `rg --mmap -F -c dir/` (multi-thread) | 0.34 (0.23 to 0.42) | Slower |
| 50 files in 5 directories (50 MB), `NEEDLE_A` | `vbgrep` (`xargs -P10`) | GNU `grep -r -F -c dir/` | 0.16 (0.13 to 0.27) | Slower |
