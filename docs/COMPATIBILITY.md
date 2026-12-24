# Compatibility

## TL;DR

Visual Blood runs a part of VBA 7.1. On 107 test cases and 12 probes it gives the same results as Microsoft Excel, byte for byte, in the `vb` program, the C library, the Rust crate and WebAssembly.
A real macro often uses something outside that part. It then stops before it runs, with exit code 6 and the name of the missing feature. Two exceptions are [below](#names-that-give-no-clear-message).
It has been compared with one Excel build, and for a small part of its documents with one Word build. 32-bit Office and other locales are untested.

Revision `2a43868` of the engine was checked for this page on 24 December 2026.

## What the labels mean

| Label | Meaning |
|---|---|
| Measured | A case ran in Excel and in Visual Blood, and both gave the same value and type |
| Tested here | Our own tests cover it. No Excel result confirms it |
| Missing | It does not work |
| Untested | Nobody has tried it |

The reference is 64-bit Excel 16.0.20729.20116 with VBA 7.01.1164 on Windows, locale en-SG. The [test guide](TESTING.md) describes how a result is recorded.
A measured feature matches in the cases that were tried. Other uses of it can still differ.

## Language

| Feature | Status | Excel cases |
|---|---|---:|
| Integer, Long and Double arithmetic, overflow, rounding, `Mod`, `\`, `^` | Measured | 17 |
| Variant values, `Empty`, `Null`, comparison, result types | Measured | 12 |
| `Not`, `And`, `Or` and `Xor` on Booleans and numbers | Measured | 7 |
| Strings: `&`, `+`, `Mid$`, `Left$`, `Trim$`, `InStr`, `Str`, `UCase$` | Measured | 10 |
| `ByRef`, `ByVal` and arguments in extra parentheses | Measured | 4 |
| Arrays with one dimension, any lower bound, `ReDim Preserve` | Measured | 4 |
| `If`, `For`, `Do`, `Select Case`, `Exit` | Measured | 8 |
| `On Error`, `Resume Next`, `Err`, `Option Base` | Measured | 11 |
| `Const` and names that hide each other | Measured | 2 |
| Projects with several modules and module-level variables | Measured | 2 |
| `Static` variables | Measured | 2 |
| Classes: `New`, `Set`, `Property`, `With`, `Class_Initialize`, `Class_Terminate`, late binding | Measured | 14 |
| Default members | Measured | 2 |
| `Event`, `RaiseEvent` and `WithEvents` | Measured | 3 |
| `Collection` | Measured | 4 |
| `For Each` over arrays, collections and `NewEnum` | Measured | 5 |
| `GoTo` and line labels | Tested here | |
| Compile errors about members and types | Tested here | |
| Types `Single`, `Currency`, `Date`, `Byte`, `Decimal`, `LongLong`, `LongPtr` | Missing | |
| `Enum`, `Type`, fixed-length strings | Missing | |
| Arrays with several dimensions, array parameters, arrays in a Variant, `Erase` | Missing | |
| `Optional` and `ParamArray` parameters | Missing | |
| Named arguments, except for a `Collection` | Missing | |
| `Implements`, classes with a default instance | Missing | |
| `Like`, `Option Compare`, `#If`, `GoSub`, `LSet`, `Mid` as a statement, `DefInt` | Missing | |
| Type characters after a name, as in `a%`, and date literals | Missing | |
| `Declare` and `AddressOf` | Missing, on purpose | |

## Library functions

These work: `Abs`, `CBool`, `CDbl`, `CInt`, `CLng`, `CStr`, `CVar`, `CVErr`, `Fix`, `InStr` with up to three arguments, `Int`, `IsEmpty`, `IsError`, `IsNull`, `IsObject`, `LBound`, `LCase`, `Left`, `Len`, `LTrim`, `Mid`, `Replace`, `Right`, `RTrim`, `Sgn`, `Space`, `Sqr`, `Str`, `Trim`, `TypeName`, `UBound`, `UCase` and `VarType`.
So do `vbCr`, `vbLf`, `vbCrLf`, `vbNewLine`, `vbTab`, `vbNullString` and `vbObjectError`.

All other library functions are missing. Macros often need these: `Array`, `Asc`, `Chr`, `DateAdd`, `Format`, `Hex`, `IIf`, `InStrRev`, `IsNumeric`, `Join`, `MsgBox`, `Now`, `Rnd`, `Round`, `Split`, `StrComp`, `Timer` and `Val`.

### Names that give no clear message

- **Constants.** Without `Option Explicit`, VBA takes an unknown name for a new empty variable, and so does Visual Blood. It does not know constants such as `vbTextCompare`, `vbYes`, `vbString` or `vbNullChar`, nor `FreeFile` and `Command` without arguments. In such a module they are empty, and **the program goes on with a wrong value**. With `Option Explicit` the program is refused with `VB2103` before it runs.
- **Some functions and file statements.** `Choose`, `Switch`, `CallByName`, `Filter`, `LenB`, `MonthName`, `FileLen`, `Kill`, `MkDir` and others are refused with exit code 3 and "is not defined", instead of code 6.

## Known differences from Excel

Each of these was found with Excel, but no test case covers it yet.

- With a Double counter, `For i = 1 To 1 / zero` under `On Error Resume Next` runs without a limit in Excel. Visual Blood uses the limit it had.
- Excel releases several object variables of one procedure in an order of its own. Visual Blood uses the order of declaration. It shows only when `Class_Terminate` does something visible.
- If a Variant holds an object whose default member runs code, Excel computes `v + 1` and `"z" & v` wrongly. Visual Blood gives the right result.
- A `NewEnum` that returns `Object` raises Error 13 in Excel. Visual Blood accepts it.

These are limits of Visual Blood itself:

- An error that nothing handles discards the text that the program printed before it.
- `Debug.Print` writes a number without the spaces that Office puts around it.
- Runtime errors name the line, but always column 1.
- An expression with more than about 128 operators in a row is refused.
- Collection keys ignore case in Latin, Greek and Cyrillic letters only.

## What a program cannot reach

A program gets no access to files, the network, the console, the clock, the environment, other processes or native code. The engine has no such access itself, so no setting can turn it on.

| Request | Result |
|---|---|
| `Open`, `Shell`, `CreateObject`, `GetObject`, `Environ`, `Dir`, `Declare` | Refused before the program runs, exit code 6 |
| `Kill`, `MkDir`, `ChDir`, `SendKeys` | Refused before the program runs, exit code 3 |
| `Application`, `ActiveDocument` without a host | Error 424 when used, or refused under `Option Explicit` |
| The same names in an application that offers a host | Passed to the application, which decides. A denied request ends the session with `VB4001` |

Each run also has limits, which the caller can change. The program cannot catch such a stop with `On Error`.

| Limit | Default |
|---|---:|
| Source of all modules | 1 MiB |
| Instructions of a run or a session call | 1,000,000 |
| Printed text | 64 KiB |
| Memory for variables and text | 32 MiB |
| Nested calls | 256 |

A memory limit covers the data of the program and not the whole process. A run occupies its thread until it ends. Run source that you do not trust in a worker or a process that you can stop.

## Office files and applications

| Feature | Status |
|---|---|
| List the modules of an `.xlsm` or a `vbaProject.bin` | Tested here |
| Run a module of an `.xlsm` | Tested here, from its source text |
| The same with a `.docm` | Accepted, but untested |
| Password-protected projects | Refused |
| Compiled code inside a file (p-code) | Ignored. What Office would run can differ from the source text |
| Forms and controls | Missing |
| `ActiveDocument.Range`, `Range.Text` and `Font.Bold` of Word | Measured with a small document in memory: 34 of 35 scenarios are as [in Word](HOSTS.md#what-word-did). The other one differs on purpose |
| Other Word objects | Missing |
| Excel objects | Missing |
| Office itself as the host | Missing |

## Ways to use it

The four builds in this table ran the same 114 programs: the 107 cases, the probes and 6 programs that must fail. Exit code, output and error text were the same bytes in all of them.
`make check-parity` repeats this.

| Build | Entry procedures | Projects with classes | Sessions | Host objects | Checked on |
|---|---|---|---|---|---|
| `vb` program | Yes | Yes | No | No | Linux arm64 |
| C library, ABI version 2 | Yes | Yes | Yes | No | Linux arm64, with memory and leak checks |
| Rust crate | Yes | Yes | Yes | No | Linux arm64 |
| WebAssembly module, interface 5 | Yes | Yes | Yes | No | Node 26, and Chrome on Linux |

A session keeps module-level variables from call to call. Only a program written in Blood can offer host objects today.
The WebAssembly module imports nothing from its page. Arguments of a session call go in as text, and a parameter must be `ByVal`.
The limits have the same defaults everywhere. Only the instruction limit can be changed from JavaScript, while C and Rust can change all five.

There are two demo desktops. One has an HTML page, and the other draws its whole window in Blood. Both were tried in Chrome only, at a desktop and a phone size.

GitHub's Linux x86-64 machine also passes the Excel cases with `vb`, and the tests of the C library, the Rust crate and the WebAssembly module. That was at revision `28ace7b`, which had 91 cases. The comparison of all four builds has not run there yet.
`vb.exe` builds on Windows 11 x86-64 and gives the results of Excel there: 107 of 107 cases and the 12 probe rows. The bindings have not run on Windows.
macOS, Firefox and Safari are untested.

## Reproducible builds

`make check-reproducible` builds `vb` and `visualblood.wasm` twice: in two folders, each with an empty compiler cache, and in two time zones. With Blood 0.0.21 and clang and LLD 23.1.8 on Linux arm64, both files were bit for bit the same.

**The compiler's store must be empty.** Blood keeps a store of earlier versions of the source in `.blood`. The order of the functions in the output depends on it. Two checkouts with the same source gave files of the same size but with other bytes, because one had been edited for a while. The code in them is the same. Pass an empty folder to get the reproducible file:

```sh
blood build cli.main --db "$(mktemp -d)" -o target/vb
blood build bindings/wasm --db "$(mktemp -d)" --target wasm32-unknown --emit cdylib --opt 3 --lto thin -o target/visualblood.wasm
```

`make check` and the other build commands use the normal store, so their files can differ from these. No file contains a time or a folder name that changes it.
Builds with another version of clang, or on another kind of processor, have not been compared.

## Before a release

- A capture in a second Excel or Word build, and in another locale.
- The comparison of all builds on x86-64, the bindings on Windows, and tests on macOS.
- A list of the licenses of everything that a binary contains.
- The [plan](PLAN.md) has the full list of steps.
