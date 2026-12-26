# Application integration and file handling

## TL;DR

Start with a host that collects debug output in memory. Add one Word editing operation through the same interface.
Treat reading embedded source and running a macro as separate user actions.
Keep native extensions and external automation unavailable by default.

## Host interface

The host supplies objects such as Word's ActiveDocument or Excel's Application.
The VBA engine owns naming rules, argument binding and execution. The host owns application objects and the effects of calling their methods.
Do not teach the parser the names of individual Office properties. Compile a member expression with an early-bound ID when a trusted signature is available. Use runtime name lookup otherwise.

The following messages describe the boundary. Give each one its own typed request and result.

| Operation | Input and output | Required test |
|---|---|---|
| Describe | Approved library identity and version to type and member signatures | A reference mismatch blocks execution |
| Resolve root | Global name to constant or scoped object handle | Unknown or forbidden root |
| Resolve member | Handle, spelling, access kind and locale to member ID | Ambiguous name and wrong access kind |
| Invoke | Receiver, member ID, invoke kind (`InvokeKind`) and arguments to return value and permitted reference updates | Missing argument, invalid receiver and failed conversion |
| Enumerate | Collection to iterator, next item and explicit end | Early exit and mutation during iteration |
| Release | Scoped handle and generation to released or stale | Repeated release and cross-session use |
| Debug output | Bounded string segments and line markers to an output stream | Cancellation during output |
| Close | Session to cleanup report | Exception during host cleanup |

The engine implements Resolve root, Invoke, Release and Close as [described there](ENGINE.md). Members go to the host by name, so Describe, Resolve member and Enumerate are still open.

An invoke kind (`InvokeKind`: `Method`, `PropertyGet`, `PropertyLet`, `PropertySet`) distinguishes method, property get, property let and property set. Preserve source argument order and names until resolution.
Represent an omitted argument explicitly. Keep caller locations inside the VM. For a reference update, expose an opaque borrow valid for that call only.
Validate a returned write against the declared type. Test repeated aliases and writes that occur before an error.
For the first implementation, reject reentry into a running session. Later, define nested events with a depth limit and a deterministic delivery order.

Use an opaque object ID, generation and session identifier. The host maps these to its own stable identities.
Two handles to the same underlying object must compare correctly with `Is`. A document close invalidates its children.
Reject stale or forged handles before dispatch. Clean up acquired handles on errors, cancellation and normal close.
Record unsupported operations separately from VBA errors raised by an implemented host member. Keep policy failures outside VBA error handling.

## Initial hosts

### Standalone

Start with an output buffer and deterministic service providers. Expose no document roots.
The CLI may read the selected source file before execution. That permission gives the macro no access to files.
Keep `Debug.Print` independent of the terminal. Add tests for trailing separators, whitespace and a line without a final newline.
Provide a separate mock host for tests that records requests and returns predeclared values.
Pure in-memory automation objects (`Scripting.Dictionary` and `VBScript.RegExp` with `MatchCollection`, `Match`, and `SubMatches`) live in `pkg/host` ([dictionary.blood](../pkg/host/dictionary.blood), [regexp.blood](../pkg/host/regexp.blood), [automation.blood](../pkg/host/automation.blood)). `AutomationHost` stays `caps: []` and denies OS objects (`WScript.Shell`, `Scripting.FileSystemObject`, `Shell`, `FileSystemObject`) by default.

### Word

Use a blank disposable document containing the text `draft` followed by the final paragraph mark.
Keep its selection away from the start. Run a reviewed macro that replaces the five visible characters and applies bold to the first four characters.

```vb
Option Explicit

Public Sub Main()
    Dim part As Object
    Set part = ActiveDocument.Range(0, 5)
    part.Text = "Done"
    Set part = ActiveDocument.Range(0, 4)
    part.Font.Bold = True
End Sub
```

Resolve ActiveDocument, then invoke Range with positional start and end arguments.
Implement Range.Text assignment, Range.Font lookup and Font.Bold assignment. Test this path first against a mock call log.
[word_macro_tests.blood](../pkg/host/word_macro_tests.blood) runs this macro through the engine on `MockWordHost`, with the edge and failure cases of the list below. The [comparison with Word](#what-word-did) covers the same cases.
Use [Word's Range model](https://learn.microsoft.com/en-us/office/vba/api/word.range), [Document.Range](https://learn.microsoft.com/en-us/office/vba/api/word.document.range) and [Font](https://learn.microsoft.com/en-us/office/vba/api/word.font) to define the supported members.

1. Run the same reviewed source in Word and capture the main story text as UTF-16, the range boundaries, per-character bold state and final selection.
2. Compare the editor's document model after each operation. Preserve the paragraph mark. Check whether the host updates the selection as a result of text replacement.
3. Save both outputs and reopen them. Compare visible text and formatting through normalized document observations. Ignore unrelated package metadata such as timestamps.
4. Add a zero-length insertion and a replacement that crosses a formatting boundary. Include an astral character and a separate paragraph so code unit and document-position mistakes become visible.
5. Attempt an invalid range, write to a read-only and to a protected document and close a document with a live child handle. Capture the error and any effects already applied. Never infer that an error rolled back earlier successful edits.

Extend the supported surface one operation at a time. Prioritize Paragraphs, Range duplication, InsertAfter, Find and Replace, bookmarks, styles and tables using real reviewed programs.
Track [the special final paragraph behavior of InsertAfter](https://learn.microsoft.com/en-us/office/vba/api/word.range.insertafter) independently.
Expose broad Application or Selection access only after the adapter can enforce its permissions.

For F-Office, place the Word signatures and behavior tests here. The application maps the calls to its public editing operations.
Keep the dependency direction from the application to the bindings. Avoid embedding an editor or a second document model in the compiler.
If an edit cannot be represented in the host, report the missing operation and keep the case open.

### What Word did

The macro and 34 more scenarios of [tests/host](../tests/host/WordScenarios.bas) ran in Word 16.0.20729.20116, 64 bits, locale en-SG. Two separate Word processes gave the same [result](../tests/host/observations/word-win64-en-SG.json).
`make check-word` runs the same source through the engine on `MockWordHost`. 34 of 35 scenarios match in text, bold, selection, range and returned values. Each edited document was also saved and opened again in Word, and came back the same.

Word showed these rules, and the mock now follows them:

- An edit deletes its old text and then inserts the new text. Positions behind it move along. A position inside the old text goes to its start, and a position where the new text goes in stays in front of it. This holds for the selection and for every range that the program holds. After the macro above, the selection is at 0.
- New text looks like the first character that it replaces. Inserted text looks like the character before it, or at the start of a paragraph like the character after it.
- Text for a range with the final paragraph mark leaves the mark in place, and the range still contains it.
- `Font.Bold` gives a Long: -1, 0, or 9999999 for a mixed range.
- A range that starts behind the final mark, ends too late, runs backwards or is negative raises Error 4608, "Value out of range".
- **A document that is opened read-only takes edits.** Only saving is refused. This page and the mock had expected Error 4605.
- A protected document refuses new text with Error 6124. It ignores `Font.Bold = True` without any error.

One difference is on purpose. A range of a closed document raises Error 5825 in Word, and the macro can go on. Here the engine ends the session with `VB4002`.

[capture_word.sh](../tools/reference/capture_word.sh) repeats the capture. It covers one Word build. Undo, tracked changes, tables, fields and the order of Word's own events are not in it.

### Excel and later hosts

First use a one-sheet fixture with known values in A1 and B1. Set C1 through an explicitly qualified Range using Value2.
Compare numeric type, value and error behavior after save and reopen. Then test the corresponding implicit member and default-property syntax.
Separate VBA arithmetic from Excel's formula engine. Define an explicit recalculation policy before observing formulas.
Add two-dimensional Variant arrays, multi-cell assignments, empty cells, date and currency formatting and worksheet errors.
Treat workbook events and dynamic host globals as later features. Disable automatic event entry during import.

VBScript needs a script host with explicit top-level execution and a narrow output API. VB6 needs project startup selection before any forms work.
Implement forms from measured property and event sequences, starting with a button click on one form.
Keep VBA UserForms, VB6 forms and ActiveX support separate in the feature report.

## Module import and export

### Plain source

Read `.bas` first. Add `.cls` after class binding exists. Store module name, kind, declared attributes and original byte spans.
Validate duplicate names and distinguish an exported attribute from a normal declaration.
Preserve line mappings and retain unknown metadata for diagnostics. Do not silently substitute a platform code page.
An importer can return partial source with diagnostics for inspection. Execution requires a complete supported project.

### Office containers

Use [MS-OVBA](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba) and [MS-CFB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/) as the format references.
Develop the extractor against original synthetic fixtures. Keep the extractor callable without a VM.

1. Read a bounded ZIP directory for a macro-enabled Office file. Resolve the VBA project part by the package relationships. Accept only in-package relationships. Reject ambiguous members, traversal and duplicate normalized names.
2. Open the compound file in memory. Check sector sizes, offsets and lengths before arithmetic. Detect allocation-chain cycles, truncation and references beyond the input.
3. Read the VBA directory records, references and [project code page](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/bd134afb-1cbd-4ceb-8b11-bfa822455655). Preserve module order and stream names. Bound decompression before allocating output.
4. Validate each source offset from the directory. Read the compressed source portion of the [module stream](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/c66b58a6-f8ba-4141-9382-0612abce9926) and decode with the declared code page. Return module bytes and provenance.
5. Ignore cached compiled instructions for execution. Report that the reader covers source only. Never claim source inspection establishes what a particular Office installation would execute.
6. Return an explicit unsupported status for protected or inaccessible input. Never try to defeat a protection mechanism. Opening or listing an Office file cannot trigger macro execution, auto-open events or external resource loads.

Set separate maxima for input length, member count, expanded bytes, number of streams and total source size.
Include malformed files with circular chains, conflicting names, bad offsets, unsupported encodings and truncated chunks.
Verify bounded failures and no writes outside the host's selected output. Keep extraction read-only for the first release.
For a VB6 project, resolve relative source paths inside an explicit project root. Treat referenced binaries and forms as metadata until supported.

## Native and browser integration

Start with the public Blood `Host` trait and engine API. Add a small native interface following the [Blood C example](https://github.com/anomalyco/blood/tree/dev/examples/c-library).
Document the ABI version, calling convention and the owner of every buffer. Use explicit lengths. Keep raw pointers out of VBA data.
Return result handles with a single release operation. Keep result data available until release. Validate null, length overflow and invalid UTF-8 at entry.
Expose the `Host` callback vtable (`vb_host` with `get_root`, `invoke` using `VB_INVOKE_*`, and `release_handle`) through `vb_session_open_with_host` and `vb_run_with_host` in C ABI version 2, with `Empty`, `Null`, `Bool`, `Int`, `Long`, `Double`, `Byte`, `Currency`, `Date`, `String`, `Object`, `Nothing`, and `Array` (`VB_HOST_VAL_ARRAY`, depth- and element-bounded) values. Additive `vb_host_options` (`VB_TYPELIB_WORD`, `VB_TYPELIB_EXCEL`, and optional `vb_host_invoke_named_fn`), `vb_check_with_options`, `vb_session_open_with_host_options`, `vb_run_with_host_options`, `vb_session_open_office_with_host`, and `vb_run_office_with_host` attach the generated Office/COM type libraries (`Word`, `Excel`, `Office`, `Scripting`, `VBScript_RegExp_55`, `VBIDE`, `MSForms`, `MSXML2`, `WinHttp` via [gen_typelibs.py](../tools/reference/gen_typelibs.py) into [typelibs_generated.blood](../pkg/host/typelibs_generated.blood)), forward named arguments, and load Office macro containers (standard, class, non-empty document, and predeclared UserForm modules) directly without changing `vb_host`'s layout. `For Each` over host collections uses standard COM `_NewEnum` returning `HostValue::Array`, and `InputBox`, `MsgBox`, `Load`, `Unload`, `Date`, `Now`, `Time`, and `Timer` route through the `"VBA"` root when offered by the host.
Wrap the same API in Rust with `pub trait Host`, `pub enum InvokeKind`, `pub enum TypeLibrary { Word, Excel }`, `pub enum HostValue { ..., Array(Vec<HostValue>) }`, `pub struct NamedArg`, `Engine::with_type_library` (honored by `check` and `*_with_host`), `Engine::open_session_with_host`, `Engine::run_with_host`, `Engine::open_office_with_host`, and `Engine::run_office_with_host` (with a defaulted `Host::invoke_named`), plus scoped ownership. Test drop order on partial construction, errors and callback failures.
Prevent exceptions or unwinding from crossing the boundary. Include a C consumer test independent of the Rust wrapper.

For WebAssembly, use a worker and an explicit import list. Bound linear memory, execution time and output. Copy data across the boundary or document its exact lifetime.
Refresh JavaScript views after memory growth. Keep 64-bit integer values exact. Avoid accidental conversion through a JavaScript Number.
Compare portable results with a native build under identical target rules. Verify a terminated worker cannot write to a stale document handle.

## Resource limits and trust

Start with conservative, configurable test limits. These are initial test budgets. They do not certify safe execution of arbitrary code.

| Resource | Initial test budget | Check |
|---|---|---|
| Source bytes | 1 MiB per standalone input | Before decoding |
| Parser nesting | 128 levels | On every recursive entry |
| VM calls | 256 frames | Before allocating a frame |
| Instructions | 1,000,000 per invocation | On dispatch, including backward branches |
| VM-managed allocations | 32 MiB per session | Before growth, including transient copies. Registers, text and arrays of all live frames count |
| Debug output | 64 KiB per invocation | Before buffering |
| Host requests | 1,000 per invocation | Before dispatch (implemented) |
| Wall time | 5 seconds in the isolated test worker | Independent supervisor deadline |

Test each limit independently using a small configurable value. Include a loop under `On Error Resume Next` and a host call that never returns.
Use a separate process or disposable worker for hard cancellation. An instruction counter cannot interrupt a blocked native callback.
A budget failure ends the invocation and prevents further host effects. Report partial edits already made.
Keep untrusted macro execution disabled until isolation, cleanup and denial cases have independent review.
Blood's [security notes](https://github.com/anomalyco/blood/blob/dev/.github/SECURITY.md) describe ownership checker gaps and the trust required for native bindings.
