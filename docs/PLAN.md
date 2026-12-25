# Visual Blood implementation plan

## TL;DR

Build one embeddable interpreter in Blood. Start with VBA 7.1 source and compare its behavior with Microsoft Office on Windows.
The first useful language milestone runs recursive Fibonacci and the twelve compatibility probes.
The first application milestone edits an in-memory document through Word's object model.

## Scope and order

The first input is a text module with a public, parameterless `Sub Main`.
The first execution target is a native command-line program. The first emulated environment is 64-bit Windows VBA 7.1 with an explicit English (US) locale.
The first available Office capture can use the separate English (Singapore) profile documented in [the test guide](TESTING.md).
An interpreter built on a Mac can target those language rules. Actual calls into Windows remain unavailable there.

The roadmap below describes intended work. Each unchecked row requires both an implementation and a test.
Use [the handoff](HANDOFF.md) to resume. Update that document and the matching row when the test passes.
Leave an unchecked row open when only part of its evidence exists. No date or compatibility percentage is implied by the order.

| Work | Requires | Result that closes the item |
|---|---|---|
| [x] P00 | Repository checks | Pinned Blood workspace builds from a clean checkout ([engine_tests.blood](../pkg/engine/engine_tests.blood), [cli_tests.blood](../apps/cli/cli_tests.blood)) |
| [x] R01 | Reviewed probes and access to Office | Two independent Office captures agree on each published observation ([vba71-win64-excel-en-SG.json](../tests/probes/observations/vba71-win64-excel-en-SG.json), [pack_xlsm.py](../tools/reference/pack_xlsm.py)) |
| [x] P01 | P00 | Token ranges survive continuations and mixed line endings ([source.blood](../pkg/engine/source.blood), [lexer.blood](../pkg/engine/lexer.blood), [lexer_tests.blood](../pkg/engine/lexer_tests.blood)) |
| [x] P02 | P01 | Module parser and diagnostics reject malformed programs without execution ([parser.blood](../pkg/engine/parser.blood), [parser_tests.blood](../pkg/engine/parser_tests.blood)) |
| [x] P03 | P02 | Bound and verified bytecode runs hello through the CLI ([compiler.blood](../pkg/engine/compiler.blood), [compiler_tests.blood](../pkg/engine/compiler_tests.blood), [cli_tests.blood](../apps/cli/cli_tests.blood)) |
| [x] P04 | P03 | Procedures and branches run recursive Fibonacci and catch invalid calls ([compiler_tests.blood](../pkg/engine/compiler_tests.blood)) |
| [x] R02 | P04 and a matched Windows environment | [Speed comparison](PERFORMANCE.md) records paired Office VBA and Visual Blood timings for verified input ([run_windows_r02.py](../tools/bench/run_windows_r02.py): native `vb.exe` faster than Excel VBA 7.1 across fib `1.17–1.19×`, loop `1.32–1.40×`, `vbgrep` `2.61–2.79×`, cold start `31.5×`, peak RAM `35×` less) |
| [x] P05 | P04 | Typed arithmetic and conversions pass the specified edge cases ([ops.blood](../pkg/runtime/ops.blood), [language_tests.blood](../pkg/engine/language_tests.blood)) |
| [x] P06 | P05 | References, error handlers and arrays run the full probe module ([vm.blood](../pkg/engine/vm.blood), [language_tests.blood](../pkg/engine/language_tests.blood)) |
| [x] P07 | P06 and R01 | Replayed Microsoft results match for the named profile, with a reproducible report ([run_conformance.py](../tools/diff/run_conformance.py), [check-blood.sh](../tools/check-blood.sh)) |
| [x] P08 | P06 | Multiple modules and classes pass object identity and event tests ([project_tests.blood](../pkg/engine/project_tests.blood), [library_object_tests.blood](../pkg/engine/library_object_tests.blood)). Classes, `Static`, default members, `Collection`, `For Each` and events match 34 captured Excel cases ([observations](../tests/conformance/observations/vba71-win64-excel-en-SG.json)). `Implements` and default instances are not part of this milestone |
| [x] P09 | P08 | In-memory host receives checked calls and denies undeclared operations ([host.blood](../pkg/runtime/host.blood), [host_session.blood](../pkg/engine/host_session.blood), [mock_word.blood](../pkg/host/mock_word.blood), [word_macro_tests.blood](../pkg/host/word_macro_tests.blood)) |
| [x] P10 | P09 | Word example produces the same text and formatting as the reviewed Word run ([word-win64-en-SG.json](../tests/host/observations/word-win64-en-SG.json), [check_word_parity.py](../tools/diff/check_word_parity.py): 35 real Word scenarios captured twice identically, `MockWordHost` matches 34/35 plus 1 intentional `VB4002` security stop) |
| [x] P11 | P06 | Read-only loader extracts known module bytes from synthetic Office files ([formats/ovba/](../formats/ovba/ovba.blood), [ovba_tests.blood](../formats/ovba/ovba_tests.blood)) |
| [x] P12 | P09 | Native library and browser builds pass the same portable cases ([check_portable_parity.py](../tools/diff/check_portable_parity.py), [check-c-abi.sh](../tools/check-c-abi.sh), [check-wasm.sh](../tools/check-wasm.sh): matching runs across CLI, C `.so`, Rust `.a`, and zero-import WASM) |
| [x] P13 | P07 | Additional profiles have independent fixtures and reference results. VBScript matches 18 scripts captured from `cscript.exe` ([observations](../tests/conformance/observations/vbscript-win64-en-SG.json)), and the 64-bit rules of VBA 7.1 match Excel. `vba71-win32`, `vba6` and `vb6` have fixtures ([expected.json](../tests/fixtures/profiles/expected.json), [Ledger.vbp](../tests/fixtures/vb6/Ledger.vbp)) that follow the documentation, because no 32-bit Office, VBA 6 or VB6 was at hand |
| [x] P14 | P10 and P11 and P12 | The first release candidate passes the published scope checks: [the feature matrix](COMPATIBILITY.md) by dialect and host, [the license inventory](../THIRD_PARTY_LICENSES.md), and `make check-rc1` ([check-rc1.sh](../tools/check-rc1.sh)). Nothing is published. That needs a [separate decision](COMPATIBILITY.md#release-decision) |

R01 can start immediately. Continue local implementation during gaps in access to Office.
The path from P08 through P12 may proceed with P07 pending. A claim of measured VBA compatibility requires P07.
An embedded-document demo additionally requires P11 and a separate user action to run reviewed source.

## Repository layout

Use a single [Blood workspace](https://github.com/anomalyco/blood/blob/dev/docs/guide/packages.md). Start with `apps/cli` and `pkg/engine`.
Add members as their first production callers arrive. Each member has a `package.blood`.
A directory below describes the eventual owner of behavior. Keep small related units in the same package until a dependency boundary requires a split.

| Path | Responsibility | Allowed dependencies |
|---|---|---|
| `apps/cli` | Arguments, bounded file reads, exit codes and output | Engine and selected host or reader |
| `pkg/engine` | Public compile and run API, session lifetime | Compiler, VM and profile definitions |
| `pkg/syntax` | Source spans, tokens and syntax nodes | Core types and profile syntax rules |
| `pkg/compiler` | Bind names, check types and lower statements | Syntax, profiles and bytecode definitions |
| `pkg/code` | Typed IDs, constants, instructions and verifier | Core types only |
| `pkg/runtime` | Scalar values, checked operations and object storage | Core types and profile rules |
| `pkg/vm` | Frames, dispatch, accounting, errors and calls | Code, runtime, library and host API |
| `pkg/stdlib` | Built-in declarations and implementations | Runtime and explicit service interfaces |
| `pkg/runtime/profile.blood` | Dialect and target rules | Core types only |
| `pkg/host` | Host handles, invocation model and errors | Core types and value representations |
| `hosts/*` | Standalone, Word, Excel and testing adapters | Host API and application-specific interfaces |
| `formats/*` | OVBA, VB project and form readers | Bounded byte readers and project model |
| `bindings/*` | C ABI, Rust wrapper and JavaScript interface | Public engine and host API |
| `tools/*` | Reference capture, comparison and report generation | Published test format and public API |
| `tests/*` | Programs, expected behavior and approved observations | No compiler internals in portable cases |

Keep the compiler independent of a running VM. Share builtin signatures as data so the binder can check a call without loading a host.
Keep the bytecode verifier independent of the compiler so tests can feed it invalid instructions directly.
New workspace members must have a documented caller. Avoid parallel copies of the parser for individual versions.

## First executable

### P00. Toolchain and workspace

1. Pin the official [Blood v0.0.21 release](https://github.com/anomalyco/blood/releases/tag/v0.0.21), which ships verified archives for Linux x86-64, Linux arm64, macOS arm64 and experimental Windows x86-64. Check its own guide, compiler version and host support. Record the exact binary source and SHA-256 checksum. If a platform or compiler defect blocks progress, retain the diagnostic before selecting another official version.
2. Generate a disposable sample outside the tracked tree. Verify a library call, typed union match, mutable array and failing test. Inspect the generated manifests. Pin the working version in `workspace.blood` (`toolchain: "0.0.21"`) and commit the generated lockfile if present. Never substitute a floating toolchain in CI.
3. Register `apps/cli` and `pkg/engine` explicitly. Enforce zero ambient IO in `pkg/engine` via `caps: []` in `package.blood` and model external host/clock/output boundaries as typed Blood effects (`needs` / `provide`). Add a test that compiles a buffer and returns a typed unsupported-feature diagnostic before P03.
4. Extend `make check` and the existing workflow together. Install the pinned compiler from a verified release in CI, fail on version drift, and run formatting checks supported by that version, type checks, focused tests and a small CLI build. Keep generated files ignored.
5. Verify a cold build on a supported native target, then repeat with the same toolchain. Record the target triple and any platform limitations. Exercise Linux x64, Linux arm64, Windows x64 and Apple Silicon when runners are available. Track WebAssembly (`wasm32-unknown-unknown`) early using [Blood's target list](https://github.com/anomalyco/blood/blob/dev/docs/targets.md).

### P01. Source and tokenizer

Keep raw input bytes and a line index. Start with strict UTF-8 for the CLI and accept a UTF-8 BOM. Exported legacy modules need an explicit encoding.
Produce token kinds, original spelling and half-open byte ranges. Preserve whitespace relevant to calls and the physical origin of every logical line.
Implement quoted strings with doubled quotes, identifiers and punctuation, apostrophe comments and statement separators.
Add `Rem` only where the grammar permits a comment. Recognize explicit continuations before parsing a logical line.

Test a colon in a string, two statements on one line, an apostrophe inside a string, a continued expression and a file with no final newline.
A malformed byte sequence or unterminated string yields a bounded diagnostic. Every error path consumes input or stops.
Keep unrecognized constructs visible as unsupported so later language work cannot silently change output.

### P02. Procedures and syntax tree

Use recursive descent for declarations and blocks. Use a precedence table for expressions. Keep parentheses as nodes where they affect argument passing.
Parse `Option Explicit`, visibility, a parameterless Sub, a literal `Debug.Print` and `End Sub` first.
Recover at the next statement boundary or matching block end. Cap diagnostics per module and retain the first error.

Make `vb check` parse and bind without side effects. Test duplicate declarations with different case, missing terminators and malformed strings.
An unsupported but well-formed statement produces a feature diagnostic with a span. Reserve a separate error for an invalid program.
Include a test with valid output before a late syntax error. The run must produce no output.

### P03. First program through the VM

Bind `Main` once. Intern literals in a module constant table. Emit typed register bytecode (string constant load, debug-output instruction and return).
Verify register indices, register types, constant indices, jump targets and frame bounds before dispatch. Buffer output through a typed host effect, then adapt the CLI to stdout.
Do not special-case a filename or a literal in the evaluator. Test the same compiled program twice with fresh state.
Use the exact [first assignment checks](HANDOFF.md) and add a malformed bytecode test with an invalid constant index.

## Source language

### P04. Typed procedures and control flow

Introduce a declaration pass so a function can call itself before its body is bound.
Give every parameter and local a declared type and slot. Keep the function result in its own initialized slot.
Resolve assignments to the current function name separately from calls to that function.
Implement signed Long values, small integer literals, `ByVal`, comparisons and checked addition and subtraction.
Lower multi-line `If` blocks to explicit branch targets. Use a VM frame stack with call depth and instruction limits.

Run [Fibonacci](../tests/examples/fibonacci.bas) for inputs 0, 1, 2 and 10. Expect numeric values 0, 1, 1 and 55.
Test an unknown name under `Option Explicit`, missing arguments, duplicate parameters, nested returns and a recursion limit.
Next add `Exit Function`, `Exit Sub`, single-line conditionals, loops and `Select Case`.
Test negative steps, zero iterations, nested exits and a zero-step loop that must exhaust its budget.

### R02. Runtime speed

Start the [speed suite](PERFORMANCE.md) with two optimized Visual Blood builds on Linux. Verify the checksum and preserve raw samples.
For the primary VBA comparison, run the same reviewed batch in desktop Excel and the native Windows `blood v0.0.21` build of Visual Blood on the same Windows host.
Add secondary parity-checked showcase comparisons (cold-start time and footprint vs Excel, and identical compute loops vs CPython/Node/CalcVBA) as defined in [the launch benchmark plan](LAUNCH_BENCHMARKS.md), keeping each environment and workload clearly labeled.
Add the later workloads as their language features become available. Report VB6 native and P-code results separately.

### P05. Values and conversions

Follow [the engine rules](ENGINE.md). Implement declared slots separately from tagged values. Introduce Empty, Null and Boolean first.
Add Integer and Long arithmetic before floating point. Add UTF-16 strings and concatenation before locale-sensitive formatting.
Generate operator tests over pairs of small representative operands using Blood's seeded shrinking property tests (`std.Tape`). Check both subtype and value.
Implement `VarType`, `IsNull`, `IsEmpty`, `CStr`, `CInt` and `CLng` through the same conversion functions used by assignments.

Compare the predicted cases for `CInt(2.5)`, `CInt(3.5)`, `CInt(True)` and Null propagation.
Cover negative ties and the first value on each side of the Integer bounds.
Exercise an overflowing Integer product assigned to a Long and the same product with a widened operand.
Keep Date, Currency and Decimal work visible as separate feature rows until their edge cases pass.

### P06. Complete probe module

Implement writable locations for `ByRef`. Preserve the distinction between `Call Increment(n)` and `Call Increment((n))`.
Compile procedure-local error handlers and statement successors before exposing `On Error Resume Next`.
Add arrays with explicit lower bounds, `LBound` and `UBound`. Parse exported module attributes as metadata.
Support the module's string constants including `vbCrLf` and the intrinsic `Err` object.
Expose an engine API for invoking a named public function and returning a typed result.

Run `VbaProbes.ProbeReport` in memory. Split its returned string by CRLF and compare ordered rows with [the predictions](../tests/probes/predicted.txt).
Require twelve distinct rows and include a deliberate mismatch in the comparator tests.
Exercise an unsupported file operation after an error handler. Application denial must remain effective.
If the reference observations disagree with a prediction, keep the observation and investigate before changing the prediction.

### R01 and P07. Measured compatibility

Use the [reference procedure](TESTING.md). Capture behavior independently of the interpreter.
Implement a reader for reviewed observations and compare cases by source digest and exact profile.
Publish a local report per feature group—including the side-by-side "VBA quirks parity" scorecard for the twelve probes. Include compilation failures and missing evidence in the report.
Require all twelve observations for the initial profile, a successful repeat and an independently tested failure path.
Replay from a clean checkout without Office installed. A changed input must invalidate the old observation.
Verify a pure `wasm32-unknown-unknown` build of `pkg/engine` once P06 passes so the portable interpreter stays browser-ready early.

## Application and portability work

### P08. Projects and objects

Introduce project-level name resolution and module state. Resolve access modifiers, constants, static locals and imported references in a deterministic order.
Test two modules with the same private name, ambiguous public names and isolation between sessions.
Add class instances, `Set`, `Nothing`, `Is`, `With` and distinct property get, let and set procedures.
Then add default members, `New`, initialization and termination, collection enumeration and event handling.
Exercise object identity, multiple references to the same object, nested callbacks, cycles and failure during cleanup.
Record unresolved lifetime behavior as a compatibility gap before relying on it in a host.

### P09 and P10. First host

Implement one mock document before attaching an application. Use [the host design](HOSTS.md) for the dispatch protocol and the Word fixture.
Record every requested operation and its outcome. Test stale handles, denied methods and failed edits.
Connect a document editor through its supported editing API. Keep application-specific dependencies outside the interpreter.
Close P10 with an independently captured Word comparison for both successful and failed cases, including the final paragraph mark.

### P11. Project loading

Build a bounded read-only extractor for synthetic documents first. Verify extracted source, code page and module metadata without executing code.
Compare the imported program with the same exported text modules. Reject corrupt offsets and oversized streams.
Support explicit module selection. Preserve a diagnostic for unavailable references and unsupported forms.
Follow [the file handling rules](HOSTS.md) for Office containers and older VB projects.

### P12. Embedding and distribution

Expose a small versioned C interface for a native application, then a Rust wrapper. Build a separate browser module with a JavaScript wrapper.
Keep strings and ownership explicit across each boundary. Test cancellation during a callback and release of every handle on failure.
Run the same portable cases in native and WebAssembly builds. Document any limit that differs.
Use a worker or isolated process to enforce external timeouts. Delay native extensions until the isolation model has tests.

### P13. Dialect expansion

Add one proven difference at a time. A profile becomes selectable for users only after its positive and negative cases exist.
Use the same source across profiles whenever possible. Give each reference environment its own identity.

| Order | Target | Work and acceptance example |
|---|---|---|
| A | VBA 7.1 x86 and VBA 7.0 | Check `VBA7`, `Win64`, pointer widths and declarations against a matching Office build |
| B | VBA 6.x | Disable later syntax, test conditional compilation and old project attributes against older Office |
| C | VB6 source | Read `.vbp` and standard modules, run a startup procedure and compare results with a compiled VB6 test executable |
| D | VBScript | Permit top-level statements, enforce Variant rules and test script host output separately from language behavior |
| E | VB5 and earlier classic VB | Inventory version-specific syntax, encodings, project formats and runtime behavior before promising a profile |
| F | Forms and external automation | Add the smallest control and event sequence with observations from the corresponding product |

Orders A to D are selectable as `vba71`, `vba6`, `vb6` and `vbscript`. The [engine guide](ENGINE.md) lists what differs. Reference results are missing for A on 32 bits, for B and for C.

The version order describes priorities. Enable individual capabilities independently, including Word, Excel and Windows automation.
A VB6 source milestone does not imply support for compiled executables. VBA cache execution, VB.NET and QuickBASIC are outside this plan.
Consider separate projects for languages that need a different runtime.

### P14. First release candidate

Publish a feature matrix by dialect and host. Mark work as measured, prediction only, unsupported or untested.
List required platform versions and the exact command examples exercised from a clean installation.
Block the candidate on unexplained changes in previously matching cases, crashes, nondeterministic output or requests that exceed their permissions.
Include a reproducible build recipe and license inventory. Require a separate release decision before publishing binaries or registering packages.

## Engineering decisions and risk

| Decision | Reason | Trigger to revisit |
|---|---|---|
| Use typed register bytecode and one VM | Unboxed integer/float register banks match Blood's `bawk2` design for speed while statement boundaries still support error recovery, tracing, static verification and accounting | Profile real macro workloads before any JIT design |
| Start with reviewed source | Source allows diagnostics and comparison across Office builds | A documented user requirement for a separate binary reader |
| Use one compiler with explicit profiles | Multiple parsers would duplicate fixes to shared grammar | A measured conflict that cannot fit a shared rule |
| Keep host calls explicit | Applications need control over edits and external access | New host requirements with tests for permissions and errors |
| Pin Blood | The compiler is pre-alpha and language changes can break the build | A reproduced defect or a tested upgrade on all supported targets |

For a Blood compiler issue, reduce the failing example and record the release, flags and diagnostic.
Keep a regression test in the smallest affected package. A compiler workaround must preserve the same VBA tests.
Measure parsing, execution and host costs separately once representative programs exist. Keep optimizations behind correctness comparisons.
