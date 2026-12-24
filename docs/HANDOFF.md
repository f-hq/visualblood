# Implementation handoff

## TL;DR

Start with the Blood workspace and make [hello.bas](../tests/examples/hello.bas) print one line through the real compiler and VM.
Keep Microsoft Office measurements separate from predictions.
The first substantial program is [recursive Fibonacci](../tests/examples/fibonacci.bas).

## Current state (after P00, R01, P01, VM/P05 core)

- **Completed milestones on `main`:**
  - **P00**: Pinned Blood `0.0.21` workspace (`apps/cli`, `pkg/engine` with `caps: []`), integrated into `Makefile` and `.github/workflows/check.yml`.
  - **R01**: Built pure-stdlib MS-OVBA `.xlsm` packer ([pack_xlsm.py](../tools/reference/pack_xlsm.py), 6/6 unit tests) and captured **two independent 64-bit Excel `16.0.20729.20116` (`VBE7.DLL 7.01.1164`, `en-SG`) runs** via a single scoped Trusted Location without altering global `VBAWarnings`/`AccessVBOM` or touching Word. Both runs agreed byte-for-byte on all 12 rows matching [predicted.txt](../tests/probes/predicted.txt); sanitized observation recorded in [vba71-win64-excel-en-SG.json](../tests/probes/observations/vba71-win64-excel-en-SG.json).
  - **P01**: Source buffer, UTF-8 BOM, LF/CRLF/CR line index, explicit line continuations, and VBA tokenizer ([source.blood](../pkg/engine/source.blood), [lexer.blood](../pkg/engine/lexer.blood), [lexer_tests.blood](../pkg/engine/lexer_tests.blood), incl. seeded `std.Tape` property test).
  - **Core engine foundations ready for P02–P05:** Typed register bytecode IR, independent static verifier, and VM ([bytecode.blood](../pkg/engine/bytecode.blood), [verifier.blood](../pkg/engine/verifier.blood), [vm.blood](../pkg/engine/vm.blood)); VBA value semantics, Banker's rounding, and checked ops ([value.blood](../pkg/engine/value.blood), [ops.blood](../pkg/engine/ops.blood)); differential comparator, quirks scorecard, Fibonacci batch case, and ABBA benchmark harness ([tools/diff/compare.py](../tools/diff/compare.py), [tools/bench/bench_runner.py](../tools/bench/bench_runner.py)).
- **Toolchain & host verified:** `blood 0.0.21 (#584b0f4c, store vintage #84dcf744)` on `aarch64-unknown-linux-gnu` with Clang `23.1.8` / LLD `23.1.8`.
- **Tests passing:** `make check`, `make public-check`, `git diff --check` (`46/46` Blood tests, `0` lint findings), `6/6` MS-OVBA packer tests, `18/18` diff & bench harness tests.
- **Next milestones in progress:** **P02 + P03 + P04** (parser, binder, lowering to register bytecode, CLI wiring for `hello.bas`, `fibonacci.bas`, `fib_batch.bas`) and **R02** (paired Microsoft Excel VBA 7.1 + native Windows Visual Blood + CPython benchmarks).

## First assignment

Work in this repository. Implement P00 through P03 in order. Leave one coherent commit per working step.
Start R01 alongside P00. The owner reports Office is activated. A read-only check found 64-bit Word and Excel 16.0.20729.20116 and VBA 7.01.1164. The observed Windows locale was `en-SG`.
Open a separate attended Excel test session for two captures of the reviewed module. Keep the Word rendering configuration and existing documents untouched.
Preserve `en-SG` as its own profile. Do not label it `en-US`. No macro execution has been verified.
If capture is unavailable, continue local work and label predicted results clearly.

1. Check the tree and run the existing checks below. Read the pinned Blood release's package and CLI help before creating files. Record any difference from the proposed commands.
2. Add the smallest workspace that builds a CLI with an in-memory engine test. Keep the filename and CLI parsing out of the engine. Wire the pinned compiler into the same local and CI check.
3. Add a real tokenizer and procedure parser. Assert source ranges. Make an invalid module fail before output. Run the same code on LF and CRLF input.
4. Bind the entry point and compile string literals to bytecode. Verify the program before execution. Send debug output to a test buffer and then to the CLI. Test two modules that differ in text and whitespace so a hard-coded demo cannot pass.
5. Run the commands below on a clean checkout. Save only reviewable source, test inputs and small expected outputs. Report any missing tool by name with the command that failed.

Current checks run from the repository root.

```sh
git status --short --branch
make check
git diff --check
```

Proposed checks once P03 exists follow. Replace the build command here if the pinned CLI requires different syntax.

```sh
blood --version
blood check
blood test
mkdir -p target
blood build cli.main -o target/vb
target/vb check tests/examples/hello.bas
target/vb run tests/examples/hello.bas
```

Require exit 0 and no program output for the check command.
The run command must write exactly `Hello, Visual Blood` and one newline to stdout. Diagnostics go to stderr.
An unknown procedure and a malformed string must each fail with a distinct source location and no program output.
Do not start a JIT, COM server, GUI or document importer in this assignment.

## Speed comparison after P04

Keep compilation and invocation separate in P03 so a benchmark can reuse a verified program.
After P04 run the [speed suite](PERFORMANCE.md) on Linux. Use a matched Windows environment for the comparison with desktop Excel VBA.
Record any missing Windows build or Office access explicitly. No speed measurement has been made yet.

## Handoff record for the next change

Replace the starting state after each milestone. Include the last completed plan item, paths to its tests, the Blood release and build target, the commands actually run and their outcomes.
List missing reference profiles separately from failures. Give the smallest failing example and the next action for each blocker.
If the next assignment changes, update the commands and the stop condition here.
