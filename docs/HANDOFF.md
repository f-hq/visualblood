# Implementation handoff

## TL;DR

`vb` runs the full probe module and matches Microsoft Excel VBA 7.1 on all 12 probe rows and all 60 conformance cases.
Continue with modules and classes (P08).
Keep Microsoft Office measurements separate from predictions.

## Current state (after P00–P07, R01, P09 foundations)

- **Completed milestones on `main`:**
  - **P00**: Pinned Blood `0.0.21` workspace (`apps/cli`, `pkg/engine`, `pkg/host` with `caps: []`), integrated into `Makefile` and `.github/workflows/check.yml`.
  - **R01 + 60-case Excel corpus**: Pure-stdlib MS-OVBA `.xlsm` packer ([pack_xlsm.py](../tools/reference/pack_xlsm.py)) verified in two independent 64-bit Excel `16.0.20729.20116` (`VBE7.DLL 7.01.1164`, `en-SG`) runs via a single scoped Trusted Location (global Trust Center & Word untouched). Both composite 12-probe ([vba71-win64-excel-en-SG.json](../tests/probes/observations/vba71-win64-excel-en-SG.json)) and 60 standalone conformance cases ([tests/conformance/observations/vba71-win64-excel-en-SG.json](../tests/conformance/observations/vba71-win64-excel-en-SG.json)) verified byte-for-byte.
  - **P01**: Source buffer, BOM, LF/CRLF/CR line index, explicit continuations, and VBA tokenizer ([source.blood](../pkg/engine/source.blood), [lexer.blood](../pkg/engine/lexer.blood)).
  - **P02, P03, P04**: Module parser ([parser.blood](../pkg/engine/parser.blood)), two-pass binder and typed register bytecode compiler ([compiler.blood](../pkg/engine/compiler.blood)), independent static verifier ([verifier.blood](../pkg/engine/verifier.blood)), and typed register VM ([vm.blood](../pkg/engine/vm.blood)) wired to `vb check` and `vb run`. `compile_buffer` and `run_main` are cleanly separated so benchmarks reuse verified programs.
  - **P05**: Integer, Long, Double, String, Boolean and Variant values with declared and Variant arithmetic, conversions and library functions ([value.blood](../pkg/engine/value.blood), [ops.blood](../pkg/engine/ops.blood), [builtins.blood](../pkg/engine/builtins.blood), [stdlib.blood](../pkg/engine/stdlib.blood)).
  - **P06**: `ByRef` and parenthesized temporaries, one-dimensional arrays with `ReDim`, `On Error`, `Resume` and `Err`, labels, `Do` and `While` loops ([compiler.blood](../pkg/engine/compiler.blood), [vm.blood](../pkg/engine/vm.blood), [array.blood](../pkg/engine/array.blood), [err_obj.blood](../pkg/engine/err_obj.blood)).
  - **P07**: `make check` replays both Excel captures without Office. [compare.py](../tools/diff/compare.py) reports 12/12 probe rows and [run_conformance.py](../tools/diff/run_conformance.py) reports 60/60 cases. Both refuse a source that differs from the captured one.
  - **P09 foundations**: Host dispatch and mock Word document ([mock_word.blood](../pkg/host/mock_word.blood)).
- **Toolchain & host verified:** `blood 0.0.21 (#584b0f4c, store vintage #84dcf744)` on `aarch64-unknown-linux-gnu` with Clang `23.1.8` / LLD `23.1.8`.
- **CLI verified:** `vb check tests/examples/hello.bas` exits `0` with no output; `vb run tests/examples/hello.bas` prints `Hello, Visual Blood`; `vb run tests/examples/fibonacci.bas` prints `55`; `vb run --max-instructions 50000000 bench/cases/fib_recursive/fib_batch.bas` prints `676500` (default budget halts with exit `5`, `VB5002`).
- **Tests:** 156 Blood tests pass with 0 lint findings, the new language behavior in [language_tests.blood](../pkg/engine/language_tests.blood). A run of 102,400 random and mutated programs through the release `vb` gave no crash and no internal defect.
- **WebAssembly:** a one-off `wasm32-unknown-unknown` build of the engine compiled and ran a small VBA function in Node with no imports and the right result. No wasm check runs in `make check` yet.
- **Next milestones:** **P08** (several modules, module-level variables, classes), **R02** benchmarks, and **P11** (`formats/ovba`).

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

- These parts of VBA have tests but no Office observation yet: the result of `VarType(VarType(x))`, text for Doubles outside the plain range, `0 / 0`, the statement that follows a failed `If`, `For` or `Case` under `On Error Resume Next`, and Null in `Or`, `Eqv` and `Imp` with numbers.
- `Debug.Print` writes a number without the surrounding spaces that Office shows.
- A runtime error that no handler catches discards output that the program printed before it.
- Runtime diagnostics carry a line but always report column 1.
- Expressions deeper than `max_parser_depth` stop with `VB0004`. This includes a flat chain of more than about 128 operators.
- Not implemented: module-level variables and constants, `Const`, `With`, `For Each`, arrays with several dimensions, array parameters, arrays in a Variant, `Optional` parameters, named arguments, and the Single, Currency, Date, Byte and Decimal types. Each gives a `VB29xx` diagnostic and exit 6.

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
target/vb run tests/probes/VbaProbes.bas --entry VbaProbes.ProbeReport
python3 tools/diff/run_conformance.py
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
