# Compatibility testing

## TL;DR

Run the same reviewed source in Microsoft Office and Visual Blood. Compare the exact value type as well as the value.
The [twelve predictions](../tests/probes/predicted.txt) are starting hypotheses. No Microsoft capture ships with the initial plan.
Keep missing evidence visible in every compatibility report.

## First reference capture

Start with VBA 7.1 in 64-bit Excel on Windows and record the actual regional settings.
The available machine reported English (Singapore). Capture this profile separately from the planned English (US) profile.
Keep the existing machine settings unchanged. Use the matching profile for each comparison.
Excel provides a convenient way to call a function and collect the return string.
Repeat the language-only cases in Word before describing them as verified on both hosts.

1. Use an isolated, licensed Office installation with a fresh disposable workbook and no unrelated documents. Keep global macro protections in place. Use the approved process for trusted, reviewed test code.
2. Read [VbaProbes.bas](../tests/probes/VbaProbes.bas) and verify its digest against the reviewed input. Record the source revision. Do not run a module supplied by a document or a pull request in this session.
3. Record the Office product, full build and process architecture, VBA engine version, OS build, locale, calendar and time zone. Record references and conditional symbols when the case depends on them. Mark unknown fields unknown.
4. Open the Visual Basic Editor. Import the file into the workbook with File → Import File. The exported attribute at the start belongs to the file format. Pasting the whole file as code can cause a compile error.
5. Select Debug → Compile VBAProject. If compilation fails, save the failing module and location and stop this case. A compiler error and a VBA runtime error are different outcomes.
6. Open the Immediate window. Run `PrintProbes` and check that twelve rows appear. For a durable capture, have the approved harness invoke the qualified `VbaProbes.ProbeReport` function through [Excel Application.Run](https://learn.microsoft.com/en-us/office/vba/api/excel.application.run) and collect the returned string directly.
7. Retain the original result in the local capture directory. Each row has the form `case|VarType|value`. Preserve row order, signs, spacing and case. The returned string ends in CRLF. The display procedure can add a final blank line. Keep the two capture methods distinct.
8. Close the disposable workbook and repeat in a new session. Compare the two runs before recording a stable observation. A missing row, duplicate ID, dialog, unexpected process exit or timeout is a failure to collect evidence.
9. Repeat in Word with a blank test document and an explicitly qualified macro. [Word Application.Run](https://learn.microsoft.com/en-us/office/vba/api/word.application.run) resolves names in the current context. Keep the host identity on each record even if the returned strings match.

Use `git show HEAD:tests/probes/VbaProbes.bas` to obtain the canonical bytes from Git.
The working tree can use CRLF for Office imports. Hash the canonical bytes and separately hash the bytes actually imported.
Record the line-ending conversion in the capture. Check the imported bytes against the allowed conversion before execution.
Store raw files under ignored `tests/captures/`. Review and remove personal paths or document metadata before committing a small observation.

## Capture VBScript

[capture_vbscript.sh](../tools/reference/capture_vbscript.sh) runs every script of `tests/conformance/vbscript/` with `cscript.exe //Nologo` on the machine that `VB_REF_HOST` names. It needs no Office and changes no setting.
It makes two rounds that must agree byte for byte. A script that ends with an error fails the capture, because `cscript.exe` prints its path then.

```sh
VB_REF_HOST=<ssh alias> tools/reference/capture_vbscript.sh
python3 tools/diff/run_conformance.py --profile vbscript-win64-en-SG
```

Each case is one ASCII script, and its printed lines are its result. `make check` compares them with the observation, next to the Excel cases. An edited script needs a new capture.

## Capture the letters of UCase and LCase

A module of the Excel corpus can hold the characters of code page 1252 only. [capture_letters.sh](../tools/reference/capture_letters.sh) covers the rest: it asks Excel and `cscript.exe` for every character up to U+FFFF, twice each, and stops if any of the four answers differs.
[test_letters.py](../tools/diff/test_letters.py) compares the engine with the recorded [pairs.json](../tests/fixtures/letters/pairs.json), as a part of `make check`.

```sh
VB_REF_HOST=<ssh alias> tools/reference/capture_letters.sh
```

## Profiles without a reference

[test_profile_fixtures.py](../tools/diff/test_profile_fixtures.py) runs the fixtures of `tests/fixtures/` for `vba71-win32`, `vba6-win32` and `vb6-win32`. Their expectations come from Microsoft's documentation and not from a capture.
To confirm them, run [Portable.bas](../tests/fixtures/profiles/Portable.bas) in a 32-bit Office, in Office 2007 or older, and in Visual Basic 6, and compare the printed lines with [expected.json](../tests/fixtures/profiles/expected.json).

## Probe inventory

The numeric tag follows [VarType](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/vartype-function).
The table identifies the behavior under test. The prediction file owns the proposed values.
The composite module is an integration test. Split each behavior into a minimal standalone case so that one missing feature cannot hide the others.

| ID | Behavior | Paired test to add |
|---|---|---|
| uninitialized | A declared Variant starts Empty | Assign an empty string and check the subtype |
| null_add | Null propagates through addition | Compare addition with Empty |
| true_as_integer | Boolean True converts to a signed integer | Convert False, then apply bitwise Not |
| round_2_5 | Halfway conversion to the lower even integer | Convert the negative counterpart |
| round_3_5 | Halfway conversion to the higher even integer | Compare with Fix and Int |
| concat | The ampersand produces text | Compare with numeric addition |
| lower_bound | An explicit negative lower bound survives | Change Option Base with an explicit bound |
| upper_bound | The upper bound is inclusive | Read the first element beyond it |
| byref | A direct reference updates the caller | Alias the same variable twice |
| parenthesized | Extra parentheses create a temporary | Compare a ByVal parameter |
| integer_product_error | The result overflows before assignment | Capture the same error outside an inline handler |
| long_product | Widening one operand changes the result | Widen after the product and record the error |

## Test records

Give each minimal case a stable path such as `tests/conformance/arithmetic/integer-product/`.
Keep the original source and a small manifest together. Include the entry point, expected stage, applicable profiles, allowed services, resource limits and a reference to the rule being tested.
Store captured observations separately from author predictions and generated results.
Never use the candidate's own output to update its expected behavior automatically.

A proposed manifest for a new isolated case follows. The manifest names a future fixture. It is separate from the existing composite module.

```toml
id = "arithmetic.integer-product"
modules = ["Product.bas"]
entry = "Product.Probe"
profiles = ["vba71-win64-excel-en-US"]
stage = "run"
capabilities = []
instruction_limit = 10000
```

The corresponding source returns the error number as data. This makes the distinction between a handled error and an unhandled exception observable.

```vb
Attribute VB_Name = "Product"
Option Explicit
Public Function Probe() As Long
    Dim a As Integer, b As Integer, result As Long
    a = 2000
    b = 365
    On Error Resume Next
    Err.Clear
    result = a * b
    Probe = Err.Number
End Function
```

A prediction for this case would use the following structure. The same fields must have measured values before a record can be labeled as observed.

```json
{
  "schema": 1,
  "kind": "prediction",
  "case": "arithmetic.integer-product",
  "profile": "vba71-win64-excel-en-US",
  "outcome": "returned",
  "result": {"type": "Long", "value": "6"},
  "output": [],
  "mutations": []
}
```

An observation also requires the exact reference build, source digests, capture method, runner revision, capture time, repeat identifier and a reference to its reviewed origin.
Reject a missing field in a measured record. Reject an unknown schema.
Use a profile fingerprint over all behavior-affecting settings. Keep machine identity and timestamps out of the comparison key.
Give each raw capture a unique name. Do not overwrite the first run with a retry.

## Comparison rules

Compare stage and outcome before comparing a return value. Preserve diagnostic codes and source spans.
Separate localized message text from classification. A handler that returns 6 succeeded as a function. An unhandled runtime error 6 failed.

| Value | Canonical representation |
|---|---|
| Integral and Boolean | Exact subtype and signed decimal string for integers, explicit true or false for Boolean |
| Currency and Decimal | Scaled integer or coefficient, sign and scale |
| Single and Double | Raw IEEE bits and optional readable decimal text |
| Date | Raw serial representation and explicit calendar context |
| String | UTF-16 code units with explicit length, including NUL and isolated surrogates |
| Empty, Null, Nothing, Missing and Error | Separate tags, with error code when applicable |
| Array | Element type, rank, bounds per dimension and indexed elements in documented order |
| Object | Per-run identity mapped to stable test IDs with selected property snapshots |
| Output | Ordered events, preserving line breaks and spacing |
| Host edits | Ordered calls, result, final document state and errors |

Capture the subtype inside VBA before automation can coerce a value. Avoid invoking a default property while recording an object.
Use explicit type tags for strings that happen to contain `<Null>`. The simple pipe-delimited format is only for the twelve reviewed rows.
For future arbitrary text, use length-aware encoding and test separator characters, embedded CRLF and invalid Unicode sequences.
Require exact comparison by default. A numeric tolerance needs a named operation, a measured reason and a stated bound.
Record a host-dependent difference as a separate case with evidence.

## Automated runner

Build the reader and comparator first. Feed the reader a hand-authored prediction and a synthetic mismatch.
Keep the Windows reference controller separate from the portable test runner.
The controller accepts approved case identifiers from a fixed manifest. It has no option for executing remote source.
Use a dedicated interactive Windows session with a watchdog and a fresh working copy per run.
Avoid global changes to the Trust Center and programmatic project access. Pre-import reviewed fixtures when direct project access is unavailable.
Return explicit statuses for blocked macros, modal dialogs and missing automation support. An inaccessible reference host leaves a case unmeasured.

Record a matrix keyed by case ID, profile and source digest. Report matched, mismatched, unsupported, missing reference, unstable reference, stale input, infrastructure failure and explicitly inapplicable.
Count every applicable case once. Report matches over all applicable cases and publish the counts by status. Never present a subset of sampled tests as coverage of the whole language.
List both values and the first differing index when a result differs. Preserve later differences for review.

## Local and CI tests

- Put lexer and binder unit tests beside the relevant Blood source. Check diagnostics for invalid programs before comparing runtime results.
- Exercise bytecode verification directly with malformed functions. Prove that invalid programs reach no host callback.
- Run portable cases offline in normal CI. Reference capture requires a separate reviewed process. Never attach a privileged Office runner to untrusted pull-request code.
- Generate small typed expressions, valid and invalid argument lists, arrays with explicit bounds and nested handlers. Save the seed and reduce a failure to a small program. Review generated code before any reference run.
- Vary the instruction budget, call depth, input size and output quota independently. Test the final permitted operation and the next denied operation.
- Replay identical source twice in one process, then in separate processes. Compare native and browser results with the same emulated profile.
- Test the comparator itself by changing one type tag, row order, result, profile or digest. Reject duplicate and truncated records. Prove that a stale capture cannot turn a failure into a pass.

## Whole tasks

The folder `tests/tasks` holds 14 small jobs that `vb` does from outside, as a user would start it. `make check-tasks` runs them. Each has a [manifest](../tests/tasks/log-pipeline/manifest.toml), its programs and the exact output and exit code.

| Kind | Tasks |
|---|---|
| Work | A log report from three modules, a Visual Basic 6 ledger, a workbook, a Word document and a script |
| Limits | An endless loop and a memory bomb that ignore all errors, and a function that calls itself without end |
| Bad input | A broken and a truncated workbook, a project that points outside of its folder, an argument file that is not UTF-8 or too large, and a workbook that starts a program |

[check_tasks.py](../tools/check_tasks.py) makes the Office files from the modules, because Git holds no built files. A watchdog outside of `vb` kills a task after 2 seconds or at 128 MiB, so a hang fails the check and does not stop it. Every task runs twice.
The expected output was read line by line, and the numbers of the log report and the invoice were also computed in Python. No Microsoft product ran these tasks.

`VB_REF_HOST=<ssh alias> tools/check_tasks.py --windows` runs the same tasks with `vb.exe` of the last commit on a Windows machine.

## Native programs

`make check-native` compares the programs that [`vb build`](ENGINE.md#native-programs) makes with Microsoft's results and with `vb run`. [check_native.py](../tools/native/check_native.py) has these sections, and takes their names as arguments:

| Section | Check |
|---|---|
| `excel`, `scripts`, `probes` | All 156 Excel cases as one project in one executable, all 26 scripts in another, and the 12 probe rows |
| `errors` | Overflow, `Err.Raise`, both limits, the call depth and a `Declare` call give the output, message and exit code of `vb run` |
| `tasks` | The [whole tasks](#whole-tasks) and vbgrep. Each program runs in a folder with nothing but itself and its arguments, without environment variables, under the watchdog |
| `refusals` | Bad source, a bad entry, bad options and a missing compiler give a clear message and leave no file |
| `random` | Random programs ([random_programs.py](../tools/native/random_programs.py)) under random limits. Output, message, line and exit code must be those of `vb run` |
| `repeat` | Two builds in two folders give the same source and the same executable, byte for byte |
| `contents` | A build with symbols has none of the lexer, parser, compiler, verifier and interpreter loop |

`--seed N --count M` picks other random programs. Many programs go into one executable for speed ([bundle.py](../tools/native/bundle.py)). [bench_native.py](../tools/native/bench_native.py) compares the speed of native programs with `vb run`.

## Reference hierarchy

Use [MS-VBAL](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal) for portable language behavior.
Record the revision and section used for each rule. The [specification overview](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/9d9f80f7-bdf8-4d24-b15d-6bb9552d7c22) explains which behaviors depend on the host.
If a reproducible Microsoft result differs, keep the source and both results. Scope any deliberate deviation to that profile and explain the decision.
Use [CalcVBA](https://github.com/DnaCalc/CalcVBA) and [LibreOffice Basic](https://github.com/LibreOffice/core/tree/master/basic) to identify questions worth testing.
Keep independent implementations and their licenses separate from the project. Write original cases and record provenance for any imported material.
