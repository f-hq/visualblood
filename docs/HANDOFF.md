# Implementation handoff

## TL;DR

`vb` runs VBA projects with classes, collections, events, UDTs, and opt-in sandboxed File I/O, plus VBScript files and Visual Basic 6 projects. It matches Microsoft Excel VBA 7.1 on all 12 VBA quirk probe rows, all 216 conformance cases, all 20 Excel host scenarios, and all 18 Excel File I/O scenarios, and matches `cscript.exe` on all 30 VBScript cases (0 known differences).
All items of the [plan](PLAN.md) are done. The first release candidate is a state of the source: `make check-rc1` checks it, and nothing is published. The next step is the [release decision](COMPATIBILITY.md#release-decision) of the owner.
The Word macro of [HOSTS.md](HOSTS.md) gives the same document in Word and on `MockWordHost`, and the 20 Excel scenarios give the same results in Excel and on `MockExcelHost`.
Keep Microsoft Office measurements separate from predictions.

## Current state

- **Completed areas on `main`:**
  - **Workspace and CI**: Pinned Blood `0.0.23` workspace (`apps/cli`, `pkg/engine`, `pkg/host` with `caps: []`), integrated into `Makefile` and `.github/workflows/check.yml`.
  - **Excel and VBScript conformance corpora**: Pure-stdlib MS-OVBA `.xlsm` packer ([pack_xlsm.py](../tools/reference/pack_xlsm.py)) verified in two independent 64-bit Excel `16.0.20729.20116` (`VBE7.DLL 7.01.1164`, `en-SG`) runs via a single scoped Trusted Location (global Trust Center & Word untouched). Verified byte-for-byte: 12 VBA quirk probes ([vba71-win64-excel-en-SG.json](../tests/probes/observations/vba71-win64-excel-en-SG.json)), 216 standalone conformance cases ([tests/conformance/observations/vba71-win64-excel-en-SG.json](../tests/conformance/observations/vba71-win64-excel-en-SG.json)), 20 Microsoft Excel host scenarios, and 18 Excel File I/O scenarios (`make check-excel`), plus 30 `cscript.exe` VBScript cases.
  - **Source decoding and lexer**: Source buffer, BOM, UTF-8/UTF-16/CP1252 fallback, LF/CRLF/CR line index, explicit continuations, and VBA tokenizer ([source.blood](../pkg/engine/source.blood), [lexer.blood](../pkg/engine/lexer.blood)).
  - **Parser, compiler, verifier, and VM**: Module parser ([parser.blood](../pkg/engine/parser.blood)), two-pass binder and typed register bytecode compiler ([compiler.blood](../pkg/engine/compiler.blood)), independent static verifier ([verifier.blood](../pkg/engine/verifier.blood)), and typed register VM ([vm.blood](../pkg/engine/vm.blood)) wired to `vb check` and `vb run`. `compile_buffer` and `run_main` are cleanly separated so benchmarks reuse verified programs.
  - **Values and operators**: Integer, Long, Double, String, Boolean and Variant values with declared and Variant arithmetic, conversions and library functions ([value.blood](../pkg/runtime/value.blood), [ops.blood](../pkg/runtime/ops.blood), [builtins.blood](../pkg/runtime/builtins.blood), [stdlib.blood](../pkg/runtime/stdlib.blood)).
  - **References, arrays, and error handling**: `ByRef` and parenthesized temporaries, arrays with `ReDim`, `On Error`, `Resume` and `Err`, labels, `Do` and `While` loops ([compiler.blood](../pkg/engine/compiler.blood), [vm.blood](../pkg/engine/vm.blood), [array.blood](../pkg/runtime/array.blood), [err_obj.blood](../pkg/runtime/err_obj.blood)).
  - **Conformance replay**: `make check` replays both Excel captures without Office. [compare.py](../tools/diff/compare.py) reports 12/12 probe rows and [run_conformance.py](../tools/diff/run_conformance.py) reports 216/216 Excel cases and 30/30 VBScript cases with 0 known differences. Both refuse a source that differs from the captured one.
  - **Modules, classes, collections, and events**: Projects with several standard and class modules, `Const`, module-level variables, `Property` procedures, `New`, `Set`, `Is`, `TypeOf`, `With`, early and late binding, and object lifetime ([symbols.blood](../pkg/engine/symbols.blood), [members.blood](../pkg/engine/members.blood), [objects.blood](../pkg/runtime/objects.blood), [late_binding.blood](../pkg/runtime/late_binding.blood)). `Static`, `Collection` and `For Each` ([collection.blood](../pkg/runtime/collection.blood)), default members, and events ([events.blood](../pkg/runtime/events.blood)). [session.blood](../pkg/engine/session.blood) keeps module-level state between calls.
  - **Host protocol, FFI, and in-memory automation objects**: `Session.open_with_host` runs a program against a `Host` ([host.blood](../pkg/runtime/host.blood), [host_session.blood](../pkg/engine/host_session.blood)) using `InvokeKind` (`Method`, `PropertyGet`, `PropertyLet`, `PropertySet`), `invoke_named`, `HostValue::{Array, Array2D, Error, Missing}`, and `For Each` over host collections via COM `_NewEnum`, plus host-routed `InputBox`, `MsgBox`, `Load`, `Unload`, `Date`, `Now`, `Time`, `Timer`, mid-run `RaiseEvent`/`EventDone`, and opt-in typed `FileSystem` (`MemoryFileSystem` in-memory + WASM TLV `0x04 FileRequest`). `pkg/host` depends on `pkg/engine` and implements `Host` with in-memory Word and Excel mock hosts ([mock_word.blood](../pkg/host/mock_word.blood), [mock_excel.blood](../pkg/host/mock_excel.blood)), 25 generated official Microsoft Office and Windows COM type libraries (`Word`, `Excel`, `Office`, `VBIDE`, `MSForms`, `Scripting`, `VBScript_RegExp_55`, `MSXML2`, `ADODB`, `CDO`, `WinHttp`, `Shell32`, `SHDocVw`, `IWshRuntimeLibrary`, `stdole`, `MSHTML`, `DAO`, `Outlook`, `PowerPoint`, `Access`, `ADOX`, `SpeechLib`, `WbemScripting`, `WIA`, `WUApiLib` — 4,017 types, 16,072 default constants, with opt-in globals via `merge_referenced_globals` in [typelibs_generated.blood](../pkg/host/typelibs_generated.blood), reproducible via [gen_typelibs.py](../tools/reference/gen_typelibs.py)), pure in-memory `Scripting.Dictionary` ([dictionary.blood](../pkg/host/dictionary.blood)), and bounded linear-time `VBScript.RegExp` ([regexp.blood](../pkg/host/regexp.blood)) routed through [automation.blood](../pkg/host/automation.blood). The CLI exposes `--host none|word|excel` for `check`, `run`, and `build`. The same `Host` contract is exposed in C ABI version 1 (`vb_host`, `vb_host_options`, `VB_TYPELIB_WORD`, `VB_TYPELIB_EXCEL`, `VB_HOST_VAL_ARRAY`, `VB_HOST_VAL_MISSING`, `vb_check_with_options`, `vb_session_open_with_host_options`, `vb_run_with_host_options`, `vb_session_open_office_with_host`, `vb_run_office_with_host`, `vb_session_raise_event`, `vb_session_has_listener`, `vb_session_cancel`, `vb_program_info_utf8`), the Rust crate (`trait Host`, `Engine::with_type_library`, `Session::raise_event`, `Session::has_listener`, `Session::cancel`, `ProgramInfo`), and the zero-import WASM v6 Binary TLV v1 protocol ([WASM_HOST_PROTOCOL.md](WASM_HOST_PROTOCOL.md), `1.15 MiB` gzip, 0 imports).
  - **Extended types, syntax, and library functions**: `Byte`, `Date`, `Currency`, 96-bit `Decimal` (`CDec`), `Enum`, `Type` (user-defined types and UDT arrays), `LSet` (string and packed UDT byte reinterpretation), `RSet` (string), `Option Compare Binary`/`Text`, `Option Private Module`, `Then:` single-line clauses, `Implements` (including interfaces with `Public Enum`), default class instances (`VB_PredeclaredId = True`, including UserForm and `ThisDocument` loading), `ParamArray`, `Mid`/`Mid$`/`MidB` statements, named arguments on VBA library functions, type-declaration suffixes, `CByte`, `CCur`, `CDate`, `IsDate`, `IsNumeric`, `Hex`, `Oct`/`Oct$`, `Val`, `StrComp`, `Format`/`Format$`, `StrConv`, `Filter`, `DateSerial`, `TimeSerial`, `TimeValue`, `DateValue`, `Year`, `Month`, `Day`, `Hour`, `Minute`, `Second`, `Weekday`, `DateAdd`, `DateDiff`, `DatePart`, `LenB`/`LeftB`/`RightB`/`MidB`/`InStrB`/`AscB`/`ChrB`, `CallByName`, all 12 financial functions, `DefType`, `Erl`, fixed-length `String * N`, standard `Vb*` enums (`FormShowConstants`, `SystemColorConstants`, etc.), `End`, `Stop`, `GoSub`, `DoEvents`, `Beep`, `ErrObject`, `WordBasic.[...]`, Excel `[...]` Evaluate shorthand, comment line continuation, Unicode CJK/Roman/enclosed-alphanumeric identifiers, and iterative `ElseIf`/`&`/`+`/`Or`/`And`.
  - **Office containers and code pages**: Shared pure `caps: []` loader ([pkg/office](../pkg/office/office.blood)) used by CLI, C ABI, and WASM supporting `.xlsm`, `.xlam`, `.docm`, and `.dotm`, short `0x0030` `SizeExtended` records, CP1250–1258, Mac Roman (`10000`), full DBCS CP932/CP936/CP949/CP950 (with Big5-HKSCS), Mac Office CJK code pages (`10001`/`10002`/`10003`/`10008`/`10025`), nested MS-OFORMS UserForm controls, OOXML ActiveX controls, `Attribute VB_Base` host-type detection, and view-locked inspection/execution without source disclosure.
  - **Dialects and targets**: The profiles `vba71`, `vba6`, `vb6` and `vbscript` for `win64` and `win32` ([profile.blood](../pkg/runtime/profile.blood)), with conditional compilation ([conditional.blood](../pkg/engine/conditional.blood)), LongLong and `Declare`. VBScript is in [script.blood](../pkg/engine/script.blood), and `.vbp` projects are in [formats/vbp](../formats/vbp/vbp.blood) and [vb6.blood](../apps/cli/vb6.blood). `run_conformance.py --profile all` replays Excel and VBScript.
- **Toolchain & host verified:** `blood 0.0.23 (#2104e071, store vintage #ce5d0f30)` on `aarch64-unknown-linux-gnu` with Clang `23.1.8` / LLD `23.1.8`.
- **CLI verified:** `vb check tests/examples/hello.bas` exits `0` with no output; `vb run tests/examples/hello.bas` prints `Hello, Visual Blood`; `vb run tests/examples/fibonacci.bas` prints `55`; `vb run --max-instructions 50000000 bench/cases/fib_recursive/fib_batch.bas` prints `676500` (default budget halts with exit `5`, `VB5002`).
- **Tests:** 549 Blood tests pass with 0 lint findings across all workspace packages, plus 42/42 + 26/26 WASM tests, 7,015×3 C11 ABI checks (shared, shared-sanitized, static-sanitized with ASan/UBSan/LSan 0 leaks), 34 Rust tests, 122 Python tests, and 892/892 4-target parity runs (0 mismatches).
- **Native programs:** `vb build` makes an executable from every kind of source that `vb run` takes ([how it works](ENGINE.md#native-programs)). `make check-native` finds no difference to Excel on 216 cases, to `cscript.exe` on 30 scripts and to `vb run` on errors, limits, whole tasks and random programs. 120,000+ runs of random programs, most of them under random limits, gave the output, message, line and exit code of `vb run`.
- **Entry arguments:** `vb run --arg TEXT` and `--arg-file FILE` pass texts, in order, to the `ByVal` String or Variant parameters of the entry. The CLI maps or reads the file, so the engine still has no IO, and a large file is [never copied](ENGINE.md#lent-texts). `--max-storage-bytes N` raises the 32 MiB default.
- **vbgrep:** [vbgrep.bas](../bench/cases/vbgrep/vbgrep.bas) counts the lines of a 50 MB log that hold a fixed text. [run_vbgrep_bench.py](../tools/bench/run_vbgrep_bench.py) compares it with Python, GNU grep and ripgrep. See the numbers below.
- **WebAssembly:** `make check-wasm` builds and tests `visualblood.wasm`, and `make check-blood-ui` tests the desktop in Chrome, and in Firefox where it is installed ([browsers.mjs](../demo/web/browsers.mjs) drives both). Neither module has imports. The desktop at `/` is `vb98.wasm` alone: windows, icons, menus, wallpaper and games are drawn in Blood ([desk.blood](../apps/vb98/desk.blood), [chrome.blood](../apps/vb98/chrome.blood), [view.blood](../apps/vb98/view.blood), [paint.blood](../apps/vb98/paint.blood)). [shell.js](../demo/web/shell.js) copies each frame to the canvas and passes input on. [font.mjs](../demo/web/font.mjs) has the pixel fonts of the page: whole pixels and no smoothing at any screen resolution. Headings from 16 points on use a font of the system, cut to whole pixels. The HTML desktop is gone. `visualblood.wasm` stays as the module for other pages.
- **Native desktop:** [apps/vb98-native](../apps/vb98-native/main.blood) runs the same desktop in a window of its own, with no HTML and no JavaScript. [build-vb98-native.sh](../tools/build-vb98-native.sh) builds it here and on Windows, and `make check-vb98-native` is part of `make check-all`. `vb98.exe` drew the desktop on the graphics card of the test machine without a window. The first real run at a machine showed a cut-off banner, missing icons and a walk that stopped and went on. The first two came from Direct3D's limit of 4,096 strokes for a frame. The desk at the start now needs 153, with the Start menu open over the dungeon 190, and with all windows 1,248. The third came from the missing key releases. Both are [described here](COMPATIBILITY.md#the-desktop-without-a-browser), and [check-vb98-windows.sh](../tools/check-vb98-windows.sh) tests both on a Windows machine, in a real window with `--interactive`. A test with the fix for the keys switched off failed as it should.
- **Logo and Welcome window:** [render_logo.py](../tools/render_logo.py) is the only source of the logo and writes [the SVG](../assets/visual-blood-logo.svg) and [logo.blood](../apps/vb98/logo.blood). [welcome.blood](../apps/vb98/welcome.blood) is the window that opens first, and [intro.blood](../apps/vb98/intro.blood) has what its five tabs show and run. The Excel numbers in it are those of [PERFORMANCE.md](PERFORMANCE.md#results-on-windows).
- **Word, Excel, parity, and Windows timing:** `make check-word` compares 35 scenarios with Word, `make check-excel` compares 20 scenarios with Excel, `make check-parity` runs four builds in parity against Excel, and [PERFORMANCE.md](PERFORMANCE.md#results-on-windows) has the timing of seven programs against Excel. Excel wins one of them, arrays with `ByRef`, and the text functions are about equal. On Windows the fast calls made the plain loop 14% slower and the objects 10%, which Linux did not show. Unboxed `Byte()`, `Long()`, and `Double()` arrays now keep typed array loops off boxed Variants.
- **Whole tasks:** `make check-tasks` runs the 14 jobs of [tests/tasks](TESTING.md#whole-tasks) with a watchdog for time and memory, and `tools/check_tasks.py --windows` does the same with `vb.exe`. All pass on both systems.
- **C and Rust on Windows:** [check-c-abi-windows.sh](../tools/check-c-abi-windows.sh) builds `visualblood.dll` on the reference host and tests it: 6,889 C checks and 22 Rust tests pass. `--install-rust` puts Rust into the folder of our tools there.
- **Release checklist:** [COMPATIBILITY.md](COMPATIBILITY.md) has the feature matrix and the commands, and [THIRD_PARTY_LICENSES.md](../THIRD_PARTY_LICENSES.md) the licenses. `make check-rc1` needs a clean commit.
- **Library names and letters:** [library.blood](../pkg/runtime/library.blood) holds what the type libraries of `VBE7.DLL` and `vbscript.dll` say. All 272 constants of the VBA library have the value and the type that Excel gives them, and VBScript has its own set, mostly Integer. A library function, statement, module or enumeration that the engine does not have stops the program with `VB2920`, also without `Option Explicit`. A declaration of the program hides any of them.
- **Optional parameters, arrays and more functions:** calls of the program's own procedures take left-out and named arguments ([compile_args.blood](../pkg/engine/compile_args.blood)). Arrays have up to 60 dimensions, are values, and fit in a Variant, a Collection and each other ([array_ops.blood](../pkg/runtime/array_ops.blood), [compile_arrays.blood](../pkg/engine/compile_arrays.blood)). `Single` is a type. New in VBA: `IsMissing`, `Array`, `Split`, `Join`, `Chr`, `ChrW`, `Asc`, `AscW`, `InStrRev`, `StrReverse`, `String`, `IIf`, `CSng`, `Round`, `Rnd`, `Randomize`, `Sin`, `Cos`, `Tan`, `Atn`, `Log`, `Exp`, the `Like` operator, `Erase` and the compare argument of `InStr`. VBScript has all of them that `cscript.exe` has. The code is in [characters.blood](../pkg/runtime/characters.blood), [text_compare.blood](../pkg/runtime/text_compare.blood), [pattern.blood](../pkg/runtime/pattern.blood) and [math.blood](../pkg/runtime/math.blood), and the tests in [array_tests.blood](../pkg/engine/array_tests.blood) and [functions_tests.blood](../pkg/engine/functions_tests.blood).
- **Order of calls and `As New` arrays:** in `Rnd() - Rnd()` the right call gets the first number, as in 64-bit Excel, and formulas with several calls of `Rnd` give its numbers. `Dim a(1 To 2) As New Collection` makes the object of an element when it is read. The tests are in [order_tests.blood](../pkg/engine/order_tests.blood).
- **Fast calls and short texts:** the main loop runs `ByRef` calls, references to elements, short texts and Variants with a number itself ([fast_ops.blood](../pkg/runtime/fast_ops.blood)). See the numbers below.
- **Digits of a number:** a Double shows 15 digits and a Single 7, rounded once from the exact binary value. Excel did that for all 2200 numbers of one capture. Before, the engine rounded twice and showed another last digit for about 1 number in 40.
- **`UCase` and `LCase`** change the 973 letter pairs that Excel and `cscript.exe` change. [capture_letters.sh](../tools/reference/capture_letters.sh) records the table from both, and [test_letters.py](../tools/diff/test_letters.py) compares every character up to U+FFFF.

### Diagnostic codes

| Range | Meaning |
|---|---|
| `VB0002` to `VB0005` | Source size, encoding, nesting and register limits |
| `VB1xxx` | Invalid token |
| `VB20xx`, `VB21xx` | Invalid syntax, or a broken declaration or call rule |
| `VB29xx` | Valid VBA that is not implemented yet |
| `VB3xxx` | Verifier rejection, which is an engine defect |
| `VB4001` to `VB4003` | The host denied an operation, a handle is stale, or the host does not support the call |
| `VB4005` to `VB4999`, `VB50xx` | VBA runtime error, or a run-time policy stop |

### Known limitations

- `vb build` needs the Blood compiler and the source of the engine, which no installer brings along yet. Only Linux was tested.
- In a native program, a procedure of more than 250 instructions, or with `On Error`, runs as numbered steps. Its loops gain less speed than others.
- The corpus covers one case of each edge. The neighbors of the last 7 fixes, such as `Null Imp 5` or a `For` loop with a failed `Step`, were read from one extra Excel capture that is not in the corpus. [language_tests.blood](../pkg/engine/language_tests.blood) holds its values.
- Two results of that capture are not reproduced. With a Double counter, `For i = 1 To 1 / zero` under `On Error Resume Next` keeps running in Excel from 1 without a limit, while the engine uses the limit it had.
- Excel releases several object variables of one procedure in the order of an internal hash of their names. The engine uses the order of their declarations. Only objects whose `Class_Terminate` has visible effects show the difference.
- When a Variant holds an object whose default member runs VBA code, Excel computes wrong results: `v + 1` gives the default value alone, and `"z" & v` drops the text. With a public field as the default member the results are right. The engine gives the right result in both cases, and no conformance case covers this.
- No reference product confirms `vba71-win32`, `vba6` and `vb6`. Their fixtures follow the documentation. See [the test guide](TESTING.md).
- **80-bit arithmetic:** 64-bit Excel computes a whole expression of Doubles or Singles in registers of 80 bits and rounds it once, when it stores or passes the result. The engine rounds after each operator, as VBScript does. So the last bits differ in expressions such as `a * b + c`, `a + b - c` and `a / b * c`, and `0.1 * 3 - 0.3` is `2.77555756156289E-17` in Excel and `5.55111512312578E-17` here. The rule gave the exact bits of all 1600 results of 40 kinds of expressions. It is no fused multiply-add. Without hardware for it, each operator would cost several times as much, so this is left out.
- **Order of calls:** the engine runs the calls of an expression in the order of 64-bit Excel ([compile_order.blood](../pkg/engine/compile_order.blood)). Three things still differ. In `F(x, G(x))` with a `ByVal` Double Excel reads `x` after `G`. A method of a class whose arguments hold calls, as in `o.F(D(1) + D(2))`, runs them in another order. 32-bit VBA was not measured and goes from left to right.
- `Sin`, `Cos` and `Tan` can differ from Excel in the 15th digit. In 300 angles this was 1 for `Sin`, 0 for `Cos` and 7 for `Tan`. From an angle of 1,000,000 on it is about 1 in 75 for `Sin` and `Cos`.
- A text cannot hold one half of a surrogate pair. `ChrW(&HD83D) & ChrW(&HDE00)` with constants gives the character. A half that stands alone, and `StrReverse` of such a character, stop the program with `VB4005` as not supported yet.
- When a Double is too large for a Single variable, both raise Error 6. In Excel the variable then holds an infinite value, and the engine leaves it as it was.
- `Randomize` without a number leaves the sequence of `Rnd` as it is, because the engine has no clock.
- Arrays inside arrays go 3 levels deep for a `ByRef` argument or an assignment. More arguments behind an object in an array, such as `v(1)(2)(3)` with a Collection in `v(1)`, are missing. Both give `VB2903`.
- Host arrays: 1D arrays, 2D rectangular arrays (`HostValue.Array2D`), `HostValue.Error` (`CVErr`), `HostValue.Missing`, and `For Each` over host collections (`_NewEnum`) cross the WASM v6 Binary TLV boundary; the C ABI supports 1D `HostValue.Array` and `HostValue.Missing` (refusing 2D/Error cleanly with `VB4003`).
- VBScript: `WScript.Quit`, `CreateObject`, `Execute`, `Eval` and setting `Err.Number` are missing. They stop the script before it runs, with exit 6.
- VBScript: when `Class_Initialize` fails under `On Error Resume Next`, VBScript still assigns the object. The engine leaves the variable as it was.
- VBScript has no `CVar`, `CVErr`, `IsError`, `Str`, `IIf` or `Format`. As in `cscript.exe`, a script can use such a name for itself, and a call without a declaration raises Error 13, or Error 500 with `Option Explicit`.
- A name such as `Debug` or `TypeOf` that fails only at run time in VBScript is refused before the script runs.
- VB6 projects: user controls, forms, resource files and API calls are left out. A file name must have the spelling of the project on a file system that tells upper from lower case.
- Types of external libraries, such as `Dictionary`, require a host supplying `Scripting.Dictionary` (see `pkg/host/automation.blood`); standalone runs without a host report `VB2901`.
- A late-bound call accepts left-out arguments, but no named ones. Named arguments work on VBA library functions; left-out arguments are accepted where Excel defines a default.
- Collection keys fold the case of Latin, Greek and Cyrillic letters. Other scripts compare as they are written.
- `NewEnum` works when it returns `Variant` or `IUnknown`. Excel raises Error 13 when it returns `Object`, which the engine accepts.
- A host member gets its arguments by value. An object of the program (a VBA class instance) passed as a host argument gives `VB4003`.
- Without `Option Explicit`, a wrong spelling such as `vbYess` is an empty variable, as in Excel. So are the constants of other libraries, such as `xlUp` of Excel or `vbPixels` of Visual Basic 6. Excel knows its own `xl` constants, so there the result differs.
- The constants of `vba6` and `vb6` are those of VBA 7.1 without `vbLongLong`. No type library of the old products was at hand.
- Compile errors about members and types follow the VBA rules, but no Excel capture confirms them, because a compile error stops a capture.
- A Variant that a `ByRef` parameter or a module-level variable holds is copied for each text function when the program uses objects, because its value could be an object with a default member.
- A String register keeps its last text until the next one replaces it, as it did before for `&`. A program close to `--max-storage-bytes` can therefore stop one statement earlier than in older builds. Most stop later, because fewer copies count.
- `Debug.Print` writes a number without the surrounding spaces that Office shows.
- A runtime error that no handler catches discards output that the program printed before it.
- Runtime diagnostics carry a line but always report column 1.
- Expressions deeper than `max_parser_depth` stop with `VB0004` (flat `&`/`+`/`Or`/`And` chains and `ElseIf`/`Else`/`If` chains are flattened iteratively).
- Not implemented: full visual UserForm rendering and native OS process execution (`Shell`, `GetObject`, `Declare` native calls stop with uncatchable `VB4001` by sandbox policy).

## Checks

Run these from the repository root.

```sh
git status --short --branch
make check-rc1
make check
make check-native
git diff --check
target/vb check tests/examples/hello.bas
target/vb run tests/examples/hello.bas
target/vb run tests/examples/fibonacci.bas
target/vb build tests/examples/fibonacci.bas -o target/fibonacci
target/vb run --max-instructions 50000000 bench/cases/fib_recursive/fib_batch.bas
target/vb run tests/probes/VbaProbes.bas --entry VbaProbes.ProbeReport
python3 tools/diff/run_conformance.py
python3 tools/bench/test_vbgrep_bench.py
```

The check command exits 0 and prints nothing. Program output goes to stdout and diagnostics go to stderr.

## Speed comparison

Keep compilation and invocation separate so a benchmark can reuse a verified program.
Run the [speed suite](PERFORMANCE.md) on Linux. Use a matched Windows environment for the comparison with desktop Excel VBA.
Record any missing Windows build or Office access explicitly. The comparison with Excel on Windows is [here](PERFORMANCE.md#results-on-windows).

### Text functions on Linux

[TextBench.bas](../bench/cases/text_functions/TextBench.bas) holds one small program for each. Times are medians of 5 whole processes on the same machine as below, before and after, with an optimized `vb`. The machine was busy.

| Program | ASCII text | Other text |
|---|---:|---:|
| `Mid$(s, i, 1)` for all of 100 KB | 3800 to 10 ms | 7913 to 11 ms |
| The same on a `ByRef` parameter | 4077 to 10 ms | not measured |
| The same on a module-level variable | 4361 to 10 ms | not measured |
| The same from the end to the start | 3828 to 10 ms | 7998 to 11 ms |
| `Mid(v, i, 1)` for all of 20 KB in a Variant | 151 to 7 ms | 304 to 7 ms |
| 1000 times `Left$` and `Right$` of 1 MB | 829 to 2 ms | 1372 to 4 ms |
| 50 times `Len` and `InStr` of 10 MB in a Variant | 123 to 17 ms | 294 to 35 ms |
| `Replace` with a longer text in 10 MB | 70 to 25 ms | 104 to 36 ms |
| `UCase$` and `LCase$` of 10 MB | 86 to 18 ms | 512 to 81 ms |
| 400,000 times `Str$` | 95 to 69 ms | - |

The rows with 10 MB include 17 ms (other text: 34 ms) that the program needs to build its text. That was 44 and 90 ms before.
The text functions read their text where it is, and the VM remembers how far a long text is ASCII and where the last call was ([cursor.blood](../pkg/runtime/cursor.blood), [text_ops.blood](../pkg/runtime/text_ops.blood)). `s = s & x` appends in place.
`fib_batch.bas`, `loop_sum.bas` and `vbgrep.bas` did not change. A loop of 500,000 short `InStr` calls on a mapped file takes 34 ms instead of 31.

```sh
target/vb-opt run bench/cases/text_functions/TextBench.bas --entry MidLoop --arg "The level of a cat. "
```

### References and short texts on Linux

Medians of 11 pairs of whole processes (301 pairs for the two short ones) with an optimized `vb`, before and after, on a busy arm64 machine. The programs are the seven of [PERFORMANCE.md](PERFORMANCE.md#results-on-windows), which has the times on Windows.

| Program | Before | Now |
|---|---:|---:|
| `text_transforms`, 100 rounds | 595 ms | 159 ms |
| `array_byref`, 4,000 rounds | 933 ms | 221 ms |
| `fib_recursive` | 105 ms | 103 ms |
| `long_loop_sum` | 357 ms | 350 ms |
| `class_collection` | 622 ms | 621 ms |
| `vbgrep` | 3.51 ms | 3.54 ms |
| `source_search` | 3.54 ms | 3.58 ms |

| Statement | Before | Now |
|---|---:|---:|
| `Bump n`, ByRef Long | 140 ns | 25 ns |
| `Bump a(i)`, element as ByRef Long | 202 ns | 33 ns |
| ByRef Double | 147 ns | 25 ns |
| ByRef String | 121 ns | 30 ns |
| ByRef Variant | 217 ns | 50 ns |
| Array parameter, one update | 185 ns | 29 ns |
| `c = Mid$(t, i, 1)` | 47 ns | 13 ns |
| `b = t >= "0"` | 35 ns | 6 ns |
| `n = CLng(t)` for a digit | 60 ns | 2 ns |

### Arrays and new functions on Linux

Times for one pass of a loop with 200,000 passes, the best of 7 whole processes, on the same busy machine.

| Statement | Before | Now |
|---|---:|---:|
| `a(i Mod 100) = a(5) + 1.5`, Double | 66 ns | 22 ns |
| `t = s(5)`, String | 27 ns | 33 ns |
| `s(i Mod 100) = "abc"`, String | 51 ns | 50 ns |
| `t = v(5)`, Variant | 26 ns | 41 ns |
| `m(i Mod 10, 3) = m(4, 3) + 1`, Long | - | 26 ns |
| `x = Sin(i)` | - | 33 ns |
| `x = Rnd` | - | 86 ns |
| `s = Chr$(65)`, `n = Asc(s)` | - | 90 ns |
| `b = s Like "h*w?r*"` | - | 134 ns |
| `Split` of 1 MB into 1,000,000 parts, for each part | - | 30 ns |

An element of a Variant array costs more to read, because it can be an array itself now. `fib_batch.bas`, `loop_sum.bas` and `vbgrep.bas` did not change.

### vbgrep on Linux

Measured at revision `75f1925` with 20 ABBA pairs on one arm64 machine. Times are medians of whole processes, startup included, with the log in the page cache.
All four programs count 502 matching lines in 50,347,177 bytes. A ratio above 1 favors `vbgrep.bas`.

| Rival | vbgrep.bas | Rival time | Ratio (95% interval) | Ratio before |
|---|---:|---:|---:|---:|
| `vbgrep.py`, CPython 3.12.3 | 5.4 ms | 66.3 ms | 12.42 (9.93 to 13.48) | 3.04 |
| GNU grep 3.11 `-F -c` | 4.4 ms | 6.7 ms | 1.50 (1.48 to 1.54) | 0.34 |
| ripgrep 14.1.0 `-F -c` | 4.6 ms | 5.3 ms | 1.18 (1.15 to 1.22) | 0.20 at `8006f20` |

Before, `vb` took 19.6 ms. Of that, 12 ms went into reading the file into memory, 3 ms into giving the memory back, 4 ms into the UTF-8 check and the search, and 0.7 ms into the start and the compilation. The map costs 0.7 ms, and one pass now checks and searches. `vb` keeps 50 MB of the page cache mapped, like ripgrep, and grep needs 1.8 MB.
On the Windows reference machine the same program went from 37.8 to 27.6 ms, of which 8 ms are the start of the process.
A log with letters outside of ASCII takes about 18 ms (before: 49 ms), because every position needs a count of UTF-16 units.

The machine was not idle, with a load of 13 on 20 CPUs. Repeat the run on a quiet machine before you publish a number:

```sh
python3 tools/bench/run_vbgrep_bench.py --pairs 20
```

## Handoff record for the next change

Replace the starting state after each milestone. Include the last completed plan item, paths to its tests, the Blood release and build target, the commands actually run and their outcomes.
List missing reference profiles separately from failures. Give the smallest failing example and the next action for each blocker.
If the next assignment changes, update the commands and the stop condition here.
