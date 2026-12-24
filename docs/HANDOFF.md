# Implementation handoff

## TL;DR

The compiler and VM run [hello.bas](../tests/examples/hello.bas) and [recursive Fibonacci](../tests/examples/fibonacci.bas) from source.
Continue with typed values and conversions (P05).
Keep Microsoft Office measurements separate from predictions.

## Current state (after P00–P04, R01, 60-case Excel corpus, P05/P06/P09 foundations)

- **Completed milestones on `main`:**
  - **P00**: Pinned Blood `0.0.21` workspace (`apps/cli`, `pkg/engine`, `pkg/host` with `caps: []`), integrated into `Makefile` and `.github/workflows/check.yml`.
  - **R01 + 60-case Excel corpus**: Pure-stdlib MS-OVBA `.xlsm` packer ([pack_xlsm.py](../tools/reference/pack_xlsm.py)) verified in two independent 64-bit Excel `16.0.20729.20116` (`VBE7.DLL 7.01.1164`, `en-SG`) runs via a single scoped Trusted Location (global Trust Center & Word untouched). Both composite 12-probe ([vba71-win64-excel-en-SG.json](../tests/probes/observations/vba71-win64-excel-en-SG.json)) and 60 standalone conformance cases ([tests/conformance/observations/vba71-win64-excel-en-SG.json](../tests/conformance/observations/vba71-win64-excel-en-SG.json)) verified byte-for-byte.
  - **P01**: Source buffer, BOM, LF/CRLF/CR line index, explicit continuations, and VBA tokenizer ([source.blood](../pkg/engine/source.blood), [lexer.blood](../pkg/engine/lexer.blood)).
  - **P02, P03, P04**: Module parser ([parser.blood](../pkg/engine/parser.blood)), two-pass binder and typed register bytecode compiler ([compiler.blood](../pkg/engine/compiler.blood)), independent static verifier ([verifier.blood](../pkg/engine/verifier.blood)), and typed register VM ([vm.blood](../pkg/engine/vm.blood)) wired to `vb check` and `vb run`. `compile_buffer` and `run_main` are cleanly separated so benchmarks reuse verified programs.
  - **P05/P06/P09 foundations**: VBA value/Banker's rounding/ops ([value.blood](../pkg/engine/value.blood), [ops.blood](../pkg/engine/ops.blood)), UTF-16 string & math intrinsics ([stdlib.blood](../pkg/engine/stdlib.blood)), explicit-bound arrays & `Err`/`On Error` state machine ([array.blood](../pkg/engine/array.blood), [err_obj.blood](../pkg/engine/err_obj.blood)), and P09 Host Dispatch + Mock Word Document ([pkg/host/mock_word.blood](../pkg/host/mock_word.blood)).
- **Toolchain & host verified:** `blood 0.0.21 (#584b0f4c, store vintage #84dcf744)` on `aarch64-unknown-linux-gnu` with Clang `23.1.8` / LLD `23.1.8`.
- **CLI verified:** `vb check tests/examples/hello.bas` exits `0` with no output; `vb run tests/examples/hello.bas` prints `Hello, Visual Blood`; `vb run tests/examples/fibonacci.bas` prints `55`; `vb run --max-instructions 50000000 bench/cases/fib_recursive/fib_batch.bas` prints `676500` (default budget halts with exit `5`, `VB5002`).
- **Next milestones:** **P05–P07** (wire `value.blood`, `ops.blood`, `stdlib.blood`, `array.blood`, `err_obj.blood`, `ByRef`, `On Error Resume Next`, and `--entry` into the compiler/VM to run `VbaProbes.ProbeReport` and the 60-case Excel corpus end-to-end), **R02** benchmarks, and **P11** (`formats/ovba`).

### Diagnostic codes

| Range | Meaning |
|---|---|
| `VB0002` to `VB0005` | Source size, encoding, nesting and register limits |
| `VB1xxx` | Invalid token |
| `VB20xx`, `VB21xx` | Invalid syntax, or a broken declaration or call rule |
| `VB29xx` | Valid VBA that is not implemented yet |
| `VB3xxx` | Verifier rejection, which is an engine defect |
| `VB4xxx`, `VB50xx` | VBA runtime error, or a run-time policy stop |

### Known limitations

- `Debug.Print` writes a number without the surrounding spaces that Office shows. No Office observation covers this yet.
- A runtime error discards output that the program printed before the error.
- Runtime diagnostics carry a line but always report column 1.
- Expressions deeper than `max_parser_depth` stop with `VB0004`. This includes a flat chain of more than about 128 operators.
- The lexer recounts columns from the start of the line for each token. One line of about 900 KB takes about 20 seconds.

## Checks

Run these from the repository root.

```sh
git status --short --branch
make check
git diff --check
target/vb check tests/examples/hello.bas
target/vb run tests/examples/hello.bas
target/vb run tests/examples/fibonacci.bas
target/vb run --max-instructions 50000000 bench/cases/fib_recursive/fib_batch.bas
```

The check command exits 0 and prints nothing. Program output goes to stdout and diagnostics go to stderr.

## Speed comparison after P04

Keep compilation and invocation separate in P03 so a benchmark can reuse a verified program.
After P04 run the [speed suite](PERFORMANCE.md) on Linux. Use a matched Windows environment for the comparison with desktop Excel VBA.
Record any missing Windows build or Office access explicitly. No speed measurement has been made yet.

## Handoff record for the next change

Replace the starting state after each milestone. Include the last completed plan item, paths to its tests, the Blood release and build target, the commands actually run and their outcomes.
List missing reference profiles separately from failures. Give the smallest failing example and the next action for each blocker.
If the next assignment changes, update the commands and the stop condition here.
