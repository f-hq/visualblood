# Compatibility

## TL;DR

Visual Blood runs a part of VBA 7.1, VBA 6, Visual Basic 6 and VBScript. On 208 test cases, 12 VBA quirk probes, and 20 Excel host scenarios it gives the same results as Microsoft Excel, on 29 scripts the same as Microsoft's `cscript.exe`, and on 34 of 35 editing scenarios the same as Microsoft Word.
Those results cover 64-bit VBA 7.1 and VBScript only. For 32-bit VBA, VBA 6 and VB6 no Microsoft product was at hand, so their rules follow the documentation.
A real macro often uses something that is missing. It then stops before it runs, with exit code 6 and the name of the feature. The engine knows [every name of the VBA library](#names-of-the-library), also those that it cannot run.

This page describes the first release candidate, with the engine of revision `e7896ba`. `make check-rc1` checks it, and runs the [commands](#commands) in a fresh clone.

## Labels

| Label | Meaning |
|---|---|
| **Measured** | The same program ran in the Microsoft product and in Visual Blood, and both gave the same bytes |
| **Prediction only** | Our own tests or the documentation say so. No Microsoft result confirms it |
| **Unsupported** | It does not work |
| **Untested** | Nobody has tried it |

A measured feature matches in the cases that were tried. Other uses of it can still differ.

| Reference | Version | Recorded results |
|---|---|---|
| Microsoft Excel, 64 bits | 16.0.20729.20116, VBA 7.01.1164 | [208 cases](../tests/conformance/observations/vba71-win64-excel-en-SG.json), [12 VBA quirk probes](../tests/probes/observations/vba71-win64-excel-en-SG.json), [20 Excel scenarios](../tests/host/observations/excel-win64-en-SG.json), [letters](../tests/fixtures/letters/pairs.json) |
| Windows Script Host, 64 bits | VBScript 10.0.26100.8457 | [29 scripts](../tests/conformance/observations/vbscript-win64-en-SG.json) |
| Microsoft Word, 64 bits | 16.0.20729.20116 | [35 scenarios](../tests/host/observations/word-win64-en-SG.json) |

All of them ran on one Windows 11 machine with the locale en-SG. The [test guide](TESTING.md) describes how a result is recorded.

## Dialects

One engine runs all dialects. `--dialect` and `--target` select the profile. The [engine guide](ENGINE.md#dialects-and-targets) lists the rules that differ.

| Feature | `vba71` win64 | `vba71` win32 | `vba6` | `vb6` | `vbscript` |
|---|---|---|---|---|---|
| Numbers: arithmetic, overflow, rounding, `Mod`, `\`, `^`, `Sin`, `Log`, `Rnd` | Measured, 21 cases | Prediction only | Prediction only | Prediction only | Measured |
| Variant values, `Empty`, `Null`, comparison, `Single` | Measured, 13 | Prediction only | Prediction only | Prediction only | Measured |
| `Not`, `And`, `Or`, `Xor` | Measured, 7 | Prediction only | Prediction only | Prediction only | Measured |
| Strings: `&`, `+`, `Mid`, `Trim`, `InStr`, `UCase`, `Split`, `Join`, `Chr`, `Like` | Measured, 17 | Prediction only | Prediction only | Prediction only | Measured |
| `ByRef`, `ByVal`, arguments in extra parentheses, order of the calls in an expression | Measured, 6 | Prediction only | Prediction only | Prediction only | Measured |
| `Optional`, `IsMissing`, named arguments | Measured, 2 | Prediction only | Prediction only | Prediction only | Not in the language |
| Arrays with up to 60 dimensions, in a Variant and as a parameter, `As New`, `Array`, `ReDim Preserve`, `Erase` | Measured, 11 | Prediction only | Prediction only | Prediction only | Measured |
| `If`, `IIf`, `For`, `Do`, `Select Case`, `Exit` | Measured, 9 | Prediction only | Prediction only | Prediction only | Measured |
| `On Error`, `Err` | Measured, 12 | Prediction only | Prediction only | Prediction only | Measured |
| `Const`, and the constants of the library | Measured, 5 | Prediction only | Prediction only | Prediction only | Measured |
| Classes, `New`, `Set`, `Property`, `Class_Terminate` | Measured, 15 | Prediction only | Prediction only | Prediction only | Measured |
| Default members | Measured, 2 | Prediction only | Prediction only | Prediction only | Measured |
| `For Each` | Measured, 5 | Prediction only | Prediction only | Prediction only | Measured, arrays only |
| Several modules, module-level variables | Measured, 2 | Prediction only | Prediction only | Prediction only | Unsupported, one file |
| `Static`, `Collection`, events | Measured, 9 | Prediction only | Prediction only | Prediction only | Not in the language |
| `#If`, `LongLong`, `LongPtr` and its size | Measured, 2 | Prediction only | Prediction only | Prediction only | Not in the language |
| `Byte`, `Currency`, `Date`, `Enum`, `Type` (UDT), `Option Compare`, `Then:` | Measured, 18 cases | Prediction only | Prediction only | Prediction only | Measured for `Byte`, `Currency`, `Date` |
| `Implements`, default class instances (`VB_PredeclaredId = True`), `ParamArray`, `Option Private Module`, `Mid` / `Mid$` statement, type-declaration suffixes, named arguments on library functions, UserForm and `ThisDocument` predeclared class loading | Measured, 16 cases | Prediction only | Prediction only | Prediction only | Measured (3 scripts) |
| `TimeValue`, `DateValue`, fixed-length `String * N`, standard `Vb*` enums, `End`, `Stop`, `GoSub`, `DoEvents`, `Beep`, `ErrObject`, `WordBasic.[...]`, comment line continuation, iterative `ElseIf`, `Friend`, `MonthName`, `WeekdayName`, `FormatNumber`/`Currency`/`Percent`/`DateTime`, `Choose`, `Switch`, `Len(udt)`, `LenB`, `Error`/`Error$`, `Err.LastDllError`, `DefType`, `CallByName`, 12 financial functions, `CDec` (`Decimal`), `$` aliases, UDT arrays, `Byte()` <-> `String`, `Err.Number = 0` | Measured (208-case suite) | Prediction only | Prediction only | Prediction only | Prediction only |
| `Declare` | Prediction only. The call is denied | The same | The same | The same | Not in the language |
| `GoTo` and line labels | Prediction only | Prediction only | Prediction only | Prediction only | Not in the language |
| Code outside of procedures, `WScript.Echo` | Not in the language | Not in the language | Not in the language | Not in the language | Measured |
| `.vbp` project files | Not in the language | Not in the language | Not in the language | Prediction only | Not in the language |
| Compile errors about members and types | Prediction only | Prediction only | Prediction only | Prediction only | Prediction only |
| Locales other than en-SG | Prediction only for en-US, else unsupported | The same | The same | The same | The same |

For `vba71` win32, `vba6` and `vb6`, ten [fixtures](../tests/fixtures/profiles/expected.json) check the rules that differ from 64-bit VBA. The features that they share with it run in the same code, but nothing was compared with those products.

### Unsupported in every dialect that has it

- Full UserForm visual layouts (UserForm code modules load as predeclared classes with MS-OFORMS control names, and OOXML ActiveX controls bind on document/sheet modules).
- `LSet` and `RSet` on user-defined types.
- OS/file statements (`Open`, `Close`, `Print #`, `Dir`, `Shell`, `Kill`, `Environ`, `GetObject`, etc.) and `AddressOf`/`VarPtr`/`StrPtr`/`ObjPtr` compile cleanly and report required capabilities in `ProgramInfo` (`vb check --info`), stopping with uncatchable `VB4001` in capability-free execution.
- In VBScript: `Execute`, `Eval`, `CreateObject` for OS objects, and every member of `WScript` except `Echo`. (`Scripting.Dictionary` and `VBScript.RegExp` are available in memory through the host layer.)
- VB5 and earlier, VB.NET and QuickBASIC are not planned for this engine.

## Library functions

These work in all dialects: `Abs`, `Array`, `Asc`, `AscW`, `Atn`, `CBool`, `CByte`, `CCur`, `CDate`, `CDbl`, `Chr`, `ChrW`, `CInt`, `CLng`, `Cos`, `CSng`, `CStr`, `DateAdd`, `DateDiff`, `DatePart`, `DateSerial`, `Day`, `Exp`, `Filter`, `Fix`, `Format`, `Hex`, `Hour`, `InStr`, `InStrRev`, `Int`, `IsArray`, `IsDate`, `IsEmpty`, `IsNull`, `IsNumeric`, `IsObject`, `Join`, `LBound`, `LCase`, `Left`, `Len`, `Log`, `LTrim`, `Mid`, `Minute`, `Month`, `Oct`, `Randomize`, `Replace` with three arguments, `Right`, `Rnd`, `Round`, `RTrim`, `Second`, `Sgn`, `Sin`, `Space`, `Split`, `Sqr`, `StrComp`, `StrConv`, `String`, `StrReverse`, `Tan`, `TimeSerial`, `Trim`, `TypeName`, `UBound`, `UCase`, `Val`, `VarType`, `Weekday` and `Year`. Named arguments work on VBA library functions. `InStr`, `InStrRev`, `StrComp` and `Filter` take `vbTextCompare`, and `Option Compare Binary` / `Text` sets the module default.
VBA also has `CVar`, `CVErr`, `IIf`, `IsError`, `IsMissing` and `Str`. `CLngLng` works in 64-bit VBA and `CLngPtr` in VBA 7. A script that calls one of these gets Error 13, or Error 500 with `Option Explicit`, as in `cscript.exe`.

All other library functions are unsupported. Macros often need clock or UI functions such as `MsgBox`, `Now` and `Timer`.

**Constants.** All 272 constants of the VBA library, such as `vbTextCompare` and `vbYes`, have the value and the `VarType` that Excel gives them. VBScript has its own set, and its values were recorded with `cscript.exe`.

**`UCase` and `LCase`** change the same 973 pairs of letters as Excel and `cscript.exe`. Every character from U+0000 to U+FFFF was [compared](../tools/diff/test_letters.py).

### Names of the library

- **A name that the engine cannot run is refused** before the program starts, with `VB2920` or `VB2911` and exit code 6. This covers the functions, statements, modules and enumerations of the VBA library, and it holds without `Option Explicit` too.
- **A name that nobody knows** is a new empty variable without `Option Explicit`, as in the Microsoft products. A typing error therefore still gives an empty value there.
- **A declaration in the program** hides the library name.
- **`New RegExp` in a script** fails when the script gets there, with Error 506.

## Known differences

Each of these was found with Excel or `cscript.exe`, but no test case covers it yet.

- With a Double counter, `For i = 1 To 1 / zero` under `On Error Resume Next` runs without a limit in Excel. Visual Blood uses the limit it had.
- Excel releases several object variables of one procedure in an order of its own. Visual Blood uses the order of declaration. It shows only when `Class_Terminate` does something visible.
- If a Variant holds an object whose default member runs code, Excel computes `v + 1` and `"z" & v` wrongly. Visual Blood gives the right result.
- A `NewEnum` that returns `Object` raises Error 13 in Excel. Visual Blood accepts it.
- When `Class_Initialize` fails under `On Error Resume Next`, VBScript still assigns the object. Visual Blood leaves the variable as it was.
- **Last digits of a Double.** 64-bit Excel computes a whole expression in registers of 80 bits and rounds it once. Visual Blood rounds after each operator, as VBScript does. So `0.1 * 3 - 0.3` is `2.77555756156289E-17` in Excel and `5.55111512312578E-17` here.
- **Order of calls.** 64-bit Excel runs the calls in the right operand of a floating-point operator first, so in `Rnd() - Rnd()` the right one gets the first number. Visual Blood does the same, with [two exceptions](HANDOFF.md#known-limitations). For 32-bit VBA nobody has measured it, and there the calls run from left to right.

These are limits of Visual Blood itself:

- An error that nothing handles discards the text that the program printed before it.
- `Debug.Print` writes a number without the spaces that Office puts around it.
- Runtime errors name the line, but always column 1.
- An expression with more than about 128 operators in a row is refused.
- Collection keys ignore case in Latin, Greek and Cyrillic letters only.

## Hosts

A host gives a program objects such as `ActiveDocument`.

| Host | What works | Label |
|---|---|---|
| Standalone, as in `vb run` | `Debug.Print`, and `WScript.Echo` in scripts; `--host word` and `--host excel` attach 16 official Microsoft Office/COM type libraries (`Word`, `Excel`, `Office`, `VBIDE`, `MSForms`, `Scripting`, `VBScript_RegExp_55`, `MSXML2`, `ADODB`, `CDO`, `WinHttp`, `Shell32`, `SHDocVw`, `IWshRuntimeLibrary`, `stdole`, `MSHTML`) for checking, running, and building | Measured for `WScript.Echo`, prediction only for `Debug.Print` |
| Hosted Office embedding (C ABI v1 / Rust crate) | `HostValue::Array`, `HostValue::Missing`, `For Each` over host collections via COM `_NewEnum`, host event dispatch (`raise_event`, `has_listener`), derived `ProgramInfo`, `Session::cancel`, `InputBox`, `MsgBox`, `Load`, `Unload`, `Date`/`Now`/`Time`/`Timer` routed to root `"VBA"`, `open_office_with_host` / `run_office_with_host` | Tested via C11 (ASan/UBSan/LSan) and Rust integration suites |
| Word document in memory, `MockWordHost` | `ActiveDocument.Range`, `Range.Text`, `Font.Bold`, `Close` | Measured: 34 of 35 scenarios are [as in Word](HOSTS.md#what-word-did). The other one differs on purpose |
| Excel workbook in memory, `MockExcelHost` | `ActiveSheet`, `ActiveWorkbook`, `Worksheets`, `Sheets`, `Range`, `Cells`, `Offset`, `Resize`, `Rows`, `Columns`, `UsedRange`, `End`, `Copy`, `Clear`/`ClearContents`, `Evaluate`/`[A1]`, 2D `Range.Value` matrices, `Font.Bold`, `NumberFormat` | Measured: 20 of 20 scenarios match Microsoft Excel (`make check-excel`) |
| Zero-import WebAssembly (`visualblood.wasm`, v6) | Unified `vb_wasm_inspect_office` (unlocked + view-locked), stepped Binary TLV v1 host calls & events (`Array`, `Array2D`, `Error`/`CVErr`, `Missing`, `_NewEnum`), `ProgramInfo`, cooperative cancel | Tested in Node (`make check-wasm`, 0 host imports, golden TLV vectors + real Excel scenarios) |
| Pure in-memory automation objects (`AutomationHost`) | `Scripting.Dictionary` and `VBScript.RegExp` (`MatchCollection`, `Match`, `SubMatches`) | Prediction only, verified against clean-room `cscript.exe` probes. OS objects (`WScript.Shell`, `FileSystemObject`) remain denied |
| Other objects of Word | | Unsupported |
| Excel, Access, PowerPoint and Outlook objects | | Unsupported |
| Running inside Office, or driving Office from outside | | Unsupported |
| A host written by an application | Any object, through Blood `trait Host`, C `vb_host` (`vb_session_open_with_host` / `vb_run_with_host`), and Rust `trait Host` (`Engine::open_session_with_host` / `Engine::run_with_host`) | Prediction only. Not offered in WebAssembly yet |

| Office file | Label |
|---|---|
| List the modules of an `.xlsm`, `.xlam`, `.docm`, `.dotm` or `vbaProject.bin` (including CP1250–1258 and CP932/CP936/CP950 DBCS source) | Prediction only |
| Check or run standard, class, and non-empty document modules (`ThisDocument`, `ThisWorkbook`, `Sheet1`) from source text | Prediction only |
| Password-protected projects | Unsupported |
| Compiled code inside a file (p-code) | Unsupported. What Office would run can differ from the source text |

The files in our tests come from our own [packers](../tools/reference/pack_xlsm.py). Excel and Word opened such files. A file that Office itself saved is untested.

## What a program cannot reach

A program gets no access to files, the network, the clock, the environment, other processes or native code. The engine has no such access itself, so no setting can turn it on.
The packages of the engine, the host, the file readers, the C library and both WebAssembly modules declare an empty list of capabilities, and the compiler enforces it. Only the `vb` program may read files, its arguments and write to the terminal.

| Request | Result |
|---|---|
| `Open`, `Shell`, `CreateObject`, `GetObject`, `Environ`, `Dir`, `Kill`, `MkDir`, `ChDir`, `SendKeys` | Refused before a VBA program runs, exit code 6. A script does not have all of them, and a call of such a name fails there |
| Calling a `Declare` function | The run stops with `VB4001`, exit code 5. `On Error` cannot catch it |
| `Application`, `ActiveDocument` without a host | Error 424 when used, or refused under `Option Explicit` |
| The same names in an application that offers a host | Passed to the application, which decides. A denied request ends the session with `VB4001` |
| A `.vbp` file that names a module outside of its folder | Refused before the module is opened, exit code 3 |

Each run also has limits, which the caller can change. The program cannot catch such a stop with `On Error`.

| Limit | Default |
|---|---:|
| Source of all modules | 1 MiB |
| Instructions of a run or a session call | 1,000,000 |
| Printed text | 64 KiB |
| Memory for variables and text | 32 MiB |
| Nested calls | 256 |

A memory limit covers the data of the program and not the whole process. A run occupies its thread until it ends. Run source that you do not trust in a worker or a process that you can stop.

## Platforms

| Platform | What was checked |
|---|---|
| Linux arm64 (Ubuntu 24.04) | Everything on this page |
| Linux x86-64 (Ubuntu 26.04, GitHub) | `make check`, the Python tests, C and Rust, and WebAssembly at revision `28ace7b`. The later checks are untested there |
| Windows 11 x86-64 | `vb.exe` at revision `6213509`: 107 of 107 Excel cases of that time, the 12 probes and the [speed comparison](PERFORMANCE.md#results-on-windows). `visualblood.dll`: the same 6,889 checks from C as on Linux, and all 22 tests of the Rust crate, with the engine of revision `29ea9b4`. The tests of the engine itself have not run there |
| macOS, 32-bit systems, other Linux systems | Untested |
| Windows 11 x86-64, native desktop | See [the desktop without a browser](#the-desktop-without-a-browser) |
| Browsers | Google Chrome 159 and Firefox 162 on Linux, at a desktop and a phone size. Both play the same steps: the games, the programs, typing, moving icons and windows, and the menus. Safari is untested |

Blood builds for processors of about the last ten years: Intel Haswell or AMD Zen and newer, or AWS Graviton2 and Raspberry Pi 5 and newer. `BLOOD_CPU=generic` is for older ones and is untested here.

| Tool | Version | Needed for |
|---|---|---|
| [Blood](https://github.com/anomalyco/blood) | 0.0.23 exactly. The build refuses another version | Everything |
| Clang and LLD | 23.1.8 here, 21.1.8 on GitHub, 23.1.7 on Windows. Blood itself asks for Clang 16 or newer | Everything. `wasm-ld` for WebAssembly |
| Python | 3.12. The code needs 3.11 or newer | Checks |
| Rust | 1.99 here. The crate asks for 1.85 or newer | The Rust crate |
| Node.js | 26 here, 24 on GitHub | WebAssembly tests. The browser test needs 22 or newer |
| Ruby | 3.2 | `make public-check` |
| Google Chrome, and Firefox if there is one | 159, and 162 | `make check-blood-ui` |
| Visual Studio Build Tools | 17.14 with the Windows SDK | Building on Windows |

## Commands

Set up a fresh clone. Blood 0.0.23, Clang and LLD must be installed.

```sh
blood pkg fetch
mkdir -p target
blood build cli.main -o target/vb
export PATH="$PWD/target:$PATH"
```

Then these commands give exactly this output. `[exit N]` stands for an exit code other than 0. `make check-rc1` runs them twice in a fresh clone and compares every byte.

One module, and an instruction limit:

```console
$ vb --version
visualblood 0.1.0-dev
$ vb check tests/examples/hello.bas
$ vb run tests/examples/hello.bas
Hello, Visual Blood
$ vb run --max-instructions 50000000 bench/cases/fib_recursive/fib_batch.bas
676500
$ vb run bench/cases/fib_recursive/fib_batch.bas
bench/cases/fib_recursive/fib_batch.bas:5:1: [run/VB5002] instruction count exceeds limit of 1000000
[exit 5]
```

A project with a class, and a procedure with arguments:

```console
$ vb run tests/conformance/classes/properties/Case.bas tests/conformance/classes/properties/PropertyBag.cls --entry Case.Probe
8|8 2021 94 xy 2 True 49
$ vb run bench/cases/vbgrep/vbgrep.bas --entry CountMatches --arg-file tests/probes/predicted.txt --arg '|3|'
6
```

Other dialects and targets:

```console
$ vb run tests/fixtures/profiles/Portable.bas
VBA7 yes
VBA6 and Win32 yes
pointer 20 LongLong 8
largest + 1: 2147483648
$ vb run tests/fixtures/profiles/Portable.bas --target win32
VBA7 yes
VBA6 and Win32 yes
pointer 3 Long 4
largest + 1: Error 6
$ vb run tests/fixtures/profiles/Portable.bas --dialect vba6
VBA7 no
VBA6 and Win32 yes
pointer 3 Long 4
largest + 1: Error 6
$ vb check tests/fixtures/profiles/LongPtrType.bas --dialect vba6
tests/fixtures/profiles/LongPtrType.bas:2:10: [parse/VB2140] type 'LongPtr' needs VBA 7, and the profile is vba6-win32
[exit 3]
$ vb run tests/conformance/vbscript/calls-and-byref/script.vbs
3
6 6 6 12 6
55 Empty Empty
450 Wrong number of arguments or invalid property assignment
13
13 Type mismatch
$ vb run tests/examples/hello.bas --dialect vb6 --locale en-SG
Hello, Visual Blood
```

A Visual Basic 6 project:

```console
$ vb check tests/fixtures/vb6/Ledger.vbp
vb: tests/fixtures/vb6/Ledger.vbp: warning: 'ui\LedgerForm.frm' is left out
$ vb inspect tests/fixtures/vb6/Ledger.vbp
project: Ledger
profile: vb6-win32
type: Exe
startup: Sub Main
modules: 3
module: standard LedgerMain Main.bas
module: standard Money lib/Money.bas
module: class Account lib/Account.cls
constant: TRACE = 1
note: reference not loaded: OLE Automation
note: control not loaded: EXAMPLE.OCX
note: form not loaded: ui\LedgerForm.frm
$ vb run tests/fixtures/vb6/Ledger.vbp
vb: tests/fixtures/vb6/Ledger.vbp: warning: 'ui\LedgerForm.frm' is left out
trace: Ann has 2 entries
€10.5
$ vb check tests/fixtures/vb6/Escape.vbp
vb: tests/fixtures/vb6/Escape.vbp: line 2: '..\profiles\Portable.bas' is not a path inside the project folder
[exit 3]
```

Office files:

```console
$ python3 tools/reference/pack_xlsm.py -o target/hello.xlsm tests/examples/hello.bas
$ vb inspect target/hello.xlsm
project: VBAProject
code page: 1252
modules: 3
module: document 305 bytes ThisWorkbook
module: document 299 bytes Sheet1
module: standard 86 bytes hello
note: only source text was read; Office may run cached compiled code that differs from it
$ vb run target/hello.xlsm
Hello, Visual Blood
$ python3 tools/reference/pack_docm.py -o target/hello.docm tests/examples/hello.bas
$ vb run target/hello.docm --module hello
Hello, Visual Blood
```

Something that is missing, and something that is denied:

```console
$ printf 'Sub Main()\n    MsgBox "hi"\nEnd Sub\n' > target/msgbox.bas
$ vb run target/msgbox.bas
target/msgbox.bas:2:5: [bind/VB2920] library name 'MsgBox' is not supported yet
[exit 6]
$ printf 'Declare PtrSafe Function Beep Lib "kernel32" () As Long\nSub Main()\n    On Error Resume Next\n    Beep\nEnd Sub\n' > target/declare.bas
$ vb run target/declare.bas
target/declare.bas:1:1: [run/VB4001] native code in 'kernel32' is not available
[exit 5]
```

The other builds and checks:

| Command | What it does |
|---|---|
| `make check` | Blood tests, Excel cases, VBScript cases, probes |
| `make check-tasks` | [Whole jobs from outside](TESTING.md#whole-tasks), each with a watchdog for time and memory |
| `tools/check-vb98-windows.sh` | Builds `vb98.exe` on a Windows machine that `VB_REF_HOST` names, and looks at its pictures and its window |
| `make check-c-abi` | Builds the C library, and tests it from C and Rust with memory and leak checks |
| `tools/check-c-abi-windows.sh` | Builds `visualblood.dll` on a Windows machine that `VB_REF_HOST` names, and tests it there from C and Rust |
| `make check-wasm` | Builds `visualblood.wasm`, tests it in Node and plays the games |
| `make check-parity` | The same programs in all four builds |
| `make check-word` | The Word scenarios |
| `make check-blood-ui` | Builds `vb98.wasm`, tests the desktop, and uses it in Chrome and Firefox |
| `make check-vb98-native` | Checks and builds the desktop as a native program |
| `make check-reproducible` | Two builds from nothing, compared bit for bit |
| `make check-all` | All of the above |
| `make check-rc1` | `make check-all`, the commands of this section, the licenses and the limits of access |
| `demo/web/serve.sh` | Serves the desktop on this machine |

## Ways to use it

| Build | One procedure | Projects with classes | Sessions | Host objects | Dialects |
|---|---|---|---|---|---|
| `vb` program | Yes | Yes | No | No | All |
| C library, ABI version 1 | Yes | Yes | Yes | Yes (`vb_host`) | 64-bit VBA 7.1 |
| Rust crate 0.4.0 | Yes | Yes | Yes | Yes (`trait Host`) | 64-bit VBA 7.1 |
| WebAssembly module, interface 5 | Yes | Yes | Yes | No | 64-bit VBA 7.1 |
| Desktop, `vb98.wasm` or [a native program](#the-desktop-without-a-browser) | Yes | No | For its games | No | 64-bit VBA 7.1 |

The first four ran the same 145 programs: the 138 Excel cases of that run, the VBA quirk probes and 6 programs that must fail. Exit code, output and error text were the same bytes in all of them.
A session keeps module-level variables from call to call. Its arguments go in as text, and a parameter must be `ByVal`.
The limits have the same defaults everywhere. JavaScript can change the instruction limit only, `vb` that one and the memory, and C and Rust all five.

## The desktop without a browser

Visual Blood 98 is also a program with a window of its own. It has no HTML, no JavaScript and no browser: [apps/vb98-native](../apps/vb98-native/main.blood) opens the window through Blood's `ui.app`, and the desktop, the games and the engine are the same code as in `vb98.wasm`.

```sh
tools/build-vb98-native.sh
target/vb98-native
```

| System | State |
|---|---|
| Windows 11 x86-64 | `vb98.exe` builds: one file of about 3.3 MB. Its Direct3D 12 code drew the desktop on an NVIDIA graphics card, without a window and with exit code 0. The real window opens in about 0.3 s, and it answered every message within 150 ms while its buttons were pressed |
| Linux arm64 | Builds. Without the window libraries it says so and ends with exit code 2, which is all that was tried here |
| macOS | Untested |

- **Windows** needs nothing but its own files and `VCRUNTIME140.dll`, which Microsoft's Visual C++ runtime installs. [The script](../tools/build-vb98-native.sh) builds on a Windows machine over SSH: `VB_REF_HOST=<ssh alias> tools/build-vb98-native.sh --windows`.
- **Linux** needs `wgpu_native`, FreeType, HarfBuzz, Fontconfig, xkbcommon, and Wayland or XCB, with their headers when it is built.
- **Mouse and keys on Windows.** Blood 0.0.21 does not report the right mouse button and the release of a key there. [keyboard.blood](../apps/vb98-native/keyboard.blood) asks Windows for both, and only while the desktop has the focus. In a test that held a key for 1.5 s, the dungeon showed 44 pictures and never stood still for more than 50 ms. Without this part it showed 7 and stopped. Ctrl and a click, or Shift and F10, also open the menus of a right click. On Linux a held key walks on with each repeat of the keyboard.
- **Direct3D takes 4,096 strokes for a frame** and drops the rest, which are the topmost ones. Icons, the logo and the name on the Start menu are therefore pictures in a native window, and so is each frame of the dungeon. The desk at the start needs about 150 strokes, and all windows at once about 1,250.
- **Stalls.** The program writes a line to the error output for each message that takes 100 ms or more: `vb98.exe 2> log.txt`.
- **The check.** `VB_REF_HOST=<ssh alias> tools/check-vb98-windows.sh` draws three scenes on the graphics card, counts the strokes and looks for the logo, the dungeon, the name on the Start menu and its icons in the pictures. With `--interactive` it opens the window on the desktop of that machine, reads and presses its buttons through UI Automation, holds a key, watches the dungeon move, and fails when the window does not answer for 500 ms.
- **Access.** The program may read the clock and its arguments, and write to the terminal. The package `vb98` in it still has no capability.

## Reproducible builds

`make check-reproducible` builds `vb` and `visualblood.wasm` twice: in two folders, each with an empty compiler cache, and in two time zones. With Blood 0.0.23 and clang and LLD 23.1.8 on Linux arm64, both files were bit for bit the same.

**The compiler's store must be empty.** Blood keeps a store of earlier versions of the source in `.blood`. The order of the functions in the output depends on it. Two checkouts with the same source gave files of the same size but with other bytes, because one had been edited for a while. The code in them is the same. Pass an empty folder to get the reproducible file:

```sh
blood build cli.main --db "$(mktemp -d)" -o target/vb
blood build bindings/wasm --db "$(mktemp -d)" --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o target/visualblood.wasm
```

`make check` and the other build commands use the normal store, so their files can differ from these. No file contains a time or a folder name that changes it.
Builds with another version of clang, or on another kind of processor, have not been compared.

## Release decision

This candidate is a state of the source and not a release. Nothing has been published.
Each of these needs its own explicit approval by the owner:

- publishing a binary, a WebAssembly module or a tag
- pushing the [public export](PUBLIC_SYNC.md) or making a repository public
- registering a package, such as the Rust crate, which has `publish = false`

What a release has to carry is in [THIRD_PARTY_LICENSES.md](../THIRD_PARTY_LICENSES.md). These points are open, and the decision should take them into account:

- Nothing confirms the profiles `vba71` win32, `vba6` and `vb6`.
- Excel and Word were measured in one build and one locale.
- The four builds have not been compared on x86-64, and nothing has run on macOS.
- For Windows there is only the DLL. Blood 0.0.23 builds no static library there, so a program in C or Rust has to bring `visualblood.dll` along.
