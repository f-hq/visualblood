# Speed comparisons with Microsoft Visual Basic

## TL;DR

Use Linux for daily speed checks and for controlling a Windows test machine.
Run Visual Blood and desktop Excel in the same Windows environment for the primary VBA comparison.
Start with recursive Fibonacci after P04. Confirm the answer before accepting any timing.

On one Windows laptop, `vb.exe` is faster than Excel VBA 7.1 in the three programs tried: about 1.2 times for recursive calls, 1.3 to 1.4 times for a loop and 2.6 to 2.8 times for a text search. See [the results](#results-on-windows).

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

## First benchmark after P04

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

| First milestone | Workload | Correctness evidence |
|---|---|---|
| P04 | Recursive calls and a separate iterative Long loop | Same typed result and iteration count |
| P05 | Typed arithmetic, Variant arithmetic and string operations | Same subtype, checksum and output length |
| P06 | Array traversal, ByRef updates and error handling | Same bounds, mutations and handled errors |
| P08 | Internal method calls and property access | Same final object state |
| P10 | Word Range edits, measured separately from pure computation | Same text and formatting after reopening |
| P13 | VB6 common source subset | Same answer in each verified compilation mode |

Add portable source and manifests under `bench/cases/` when the first benchmark runs.
Keep the controller and per-platform harnesses under `tools/bench/`. Reuse the reviewed reference input policy from R01.
A report must include exact reproduction commands, source and build digests, raw samples and invalid cases. Include both reference and candidate versions.
Test the reporter with synthetic equal times, a known twofold difference, a wrong checksum and a mismatched environment. The last two must never produce a speed ratio.
Run correctness checks in general CI. Reserve speed decisions for matched controlled machines.
See [the launch benchmark and showcase plan](LAUNCH_BENCHMARKS.md) for the full launch-video benchmark lineup, cross-language comparisons, and Blood engineering receipts.

## Results on Windows

Measured on 24 December 2026 in two separate sessions with [run_windows_r02.py](../tools/bench/run_windows_r02.py). Each row has 20 pairs after 5 warm-ups, and the pairs alternate which program goes first. Every sample gave the right answer.
Times are medians, with the middle half of the samples in brackets. A ratio above 1 favors `vb.exe`. A difference of less than 5% would count as a tie.

| Program | Session | Excel, in VBA | `vb.exe`, whole process | Of which start and compile | Excel / `vb.exe` (95% interval) |
|---|---:|---:|---:|---:|---:|
| Fibonacci(20), 300 times | 1 | 259.8 ms (251.9 to 262.5) | 220.3 ms (218.5 to 222.8) | 19.8 ms | 1.17 (1.14 to 1.18) |
| | 2 | 262.0 ms (255.0 to 266.2) | 218.5 ms (216.1 to 220.6) | 19.3 ms | 1.19 (1.17 to 1.21) |
| Loop of 40.4 million steps | 1 | 645.4 ms (629.9 to 660.7) | 480.1 ms (476.6 to 485.0) | 20.0 ms | 1.32 (1.31 to 1.39) |
| | 2 | 647.6 ms (629.4 to 676.9) | 462.7 ms (455.4 to 466.4) | 19.6 ms | 1.40 (1.36 to 1.46) |
| 20 searches of a 50 MB log | 1 | 646.8 ms (645.5 to 649.1) | 247.3 ms (243.8 to 249.8) | 47.8 ms | 2.61 (2.60 to 2.64) |
| | 2 | 726.0 ms (720.6 to 730.9) | 254.6 ms (252.2 to 262.3) | 48.4 ms | 2.79 (2.75 to 2.84) |

**The two columns do not measure the same span, and the difference counts against `vb.exe`.** Excel stays open and times one batch inside VBA, with its program already compiled. `vb.exe` is a new process for each sample: Windows starts it, and it reads the files, compiles them, runs the batch and exits. "Start and compile" is the same command with no work to do. For the search it includes reading the log.

A cold start runs [hello.bas](../tests/examples/hello.bas) in a new process each time, 10 times per session. For Excel it goes from creating the process to the return of the macro, with a small workbook to open. The files were in the cache of Windows for both.

| Cold start | Session | Excel | `vb.exe` | Excel / `vb.exe` (95% interval) | Peak memory, Excel | Peak memory, `vb.exe` |
|---|---:|---:|---:|---:|---:|---:|
| hello.bas | 1 | 623.6 ms (620.6 to 624.5) | 19.7 ms (19.5 to 20.1) | 31.7 (31.0 to 31.8) | 179.0 MiB | 5.1 MiB |
| | 2 | 620.4 ms (619.6 to 623.2) | 19.7 ms (19.6 to 20.6) | 31.3 (30.1 to 31.7) | 178.8 MiB | 5.1 MiB |

Excel starts a whole spreadsheet program, and `vb.exe` only a language. This compares what it takes to run a macro, and says nothing about the quality of either program.

### Setup

| | |
|---|---|
| Processor and memory | AMD Ryzen 9 5900HX, 16 logical processors, 32 GB, on mains power |
| System | Windows 11 Pro 10.0.26200, balanced power mode, locale en-SG |
| Excel | 16.0.20729.20116, 64 bits, VBA 7.01.1164 |
| `vb.exe` | Blood 0.0.21 for Windows, `--opt 3 --lto thin`, clang 23.1.7. 1,359,360 bytes, SHA-256 `2328a855…6c091e` |
| Other load | Other programs used 6% to 11% of the processors |

The programs are [fib_batch.bas](../bench/cases/fib_recursive/fib_batch.bas), [loop_sum.bas](../bench/cases/long_loop_sum/loop_sum.bas) and [vbgrep.bas](../bench/cases/vbgrep/vbgrep.bas), called by the same small [wrappers](../bench/windows/WindowsFib.bas) in both programs. The log is the 50,347,177 bytes of [gen_log.py](../bench/cases/vbgrep/gen_log.py).

### What these numbers do not show

- They come from one laptop, one Excel build and one afternoon. The laptop was in normal use.
- Three programs are not a macro workload. Work with cells, documents, Variants, arrays and objects was not timed.
- `CountMatches` takes the text `ByVal`, so each call may copy it. Excel holds it as 100 MB of UTF-16 and Visual Blood as 50 MB of UTF-8. A part of the difference can come from that.
- The search in Excel took 12% longer in the second session. The cause is unknown.
- `vb.exe` is started by a .NET program, and Windows Defender was on.

To repeat it, set the alias of a Windows machine with Excel, Blood 0.0.21, LLVM and the Visual Studio Build Tools, and run two sessions:

```sh
VB_REF_HOST=my-windows-host tools/bench/run_windows_r02.py run
VB_REF_HOST=my-windows-host tools/bench/run_windows_r02.py run
tools/bench/run_windows_r02.py report tests/captures/windows-r02-FIRST.json tests/captures/windows-r02-SECOND.json
```
