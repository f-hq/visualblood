# Compiler and interpreter design

## TL;DR

Compile each project into an immutable in-memory program. Each run owns its mutable state.
Give the VM an explicit stack of procedure frames and record the source statement for every instruction.
This lets a caller resume after a VBA error and lets the host stop a runaway macro.

## Public surface

The signatures below describe behavior in pseudocode. Choose Blood types that compile with the pinned release.
Keep the compiler callable without opening a file or starting an application.

```text
compile(project, profile, references, limits) -> Program | Diagnostics
verify(program) -> VerifiedProgram | InvalidProgram
start(verifiedProgram, host, limits) -> Session
invoke(session, qualifiedEntry, arguments) -> Completed | VbaError | Stopped
close(session) -> CleanupReport
```

A project carries stable module IDs, names, kinds, source buffers, encoding and source maps.
A reference lists the public signatures and constants a host offers. Give the compiled program a fingerprint of the profile and signatures.
Reject an incompatible host before the first call. Keep implementation objects and document data out of the fingerprint.
Build the program once and run it in two sessions to verify that globals and object state stay separate.
A second invocation in the same live session can see module variables. Closing a session invalidates its handles.

Use distinct outcomes for invalid source, a missing feature, a VBA runtime error, a policy stop and a compiler or verifier defect.
A VBA handler must never intercept a policy stop or an internal defect.
An internal error ends the session. Return the best available source location and a stable diagnostic code.

### Proposed CLI

| Invocation | Behavior |
|---|---|
| `vb check file.bas` | Decode, parse, bind and verify without invoking procedures |
| `vb run file.bas` | Run one public parameterless Main in a fresh standalone session |
| `vb run Main.bas Other.bas Item.cls` | Run several source files as one project (implemented). An Office file is a project of its own, with all its standard and class modules |
| `vb run --max-instructions N file.bas` | Replace the default budget of 1,000,000 instructions (implemented) |
| `vb run file.bas --entry Module1.ProbeReport` | Run one public parameterless procedure, with or without the module name (implemented). See the output rule below |
| `vb run file.bas --entry Find --arg-file log.txt --arg TEXT` | Pass texts, in this order, to the `ByVal` String or Variant parameters of the entry (implemented). Without `--entry` the entry is `Main` |
| `vb run --max-storage-bytes N file.bas` | Replace the default of 32 MiB for variables, which also bounds each `--arg-file` (implemented) |
| `vb run file.bas --dialect vba71 --target win64 --locale en-US --host none|word|excel` | Select the profile (and optionally attach the official Word or Excel plus shared Office/COM type libraries), for `check`, `run`, `build` and `inspect` (implemented). See [the profiles](#dialects-and-targets) |
| `vb run script.vbs` | Run a VBScript file (implemented). The name selects the dialect |
| `vb run app.vbp` | Run the modules of a Visual Basic 6 project from `Sub Main` (implemented). `vb inspect app.vbp` lists the project and opens none of its files |
| `vb build Ledger.vbp -o ledger` | Make a native program from the same files that `vb run` takes (implemented). It takes `--entry`, `--module`, the profile and the limits like `vb run`, and `--opt 0`, `2` or `3`. See [native programs](#native-programs) |
| `vb build file.bas --emit-blood DIR` | Write the generated Blood source to a folder and build nothing, unless `-o` is there too (implemented). Without `DIR` the folder is `file-blood` |
| `vb inspect document.docm` | List modules and extraction diagnostics without starting the VM |

With `--entry`, stdout holds what the program printed and then the value a Function returned.
The value is shown as `CStr` shows it, and Null as `Null`. It gets a newline unless it already ends with one. A Sub adds nothing.
Without an `Attribute VB_Name` line, the file name without its extension is the module name. The engine API returns the typed value in `RunOutcome.Completed`.

Keep stdout for program output. The CLI can offer a separate structured report with an explicit destination.
In the CLI, use exit 0 for success, 2 for invalid arguments, 3 for input or compile failures, 4 for unhandled VBA errors, 5 for a policy stop, 6 for a missing feature and 70 for an internal defect.
Test the exit status, stdout and stderr independently. A diagnostic includes module, original line and column, stage, stable code and a short message.
Choose a stable order for diagnostics across modules. Limit the length of quoted source and redact private input in shared logs.

### Projects and sessions in the engine

`compile_project` takes the modules of a project and returns one verified program. `compile_buffer` and `run_buffer` do the same for a single standard module.
`Session.open` allocates the module-level variables. `Session.call_entry` runs one public procedure and keeps those variables, and the objects in them, for the next call. Two sessions of one program share nothing.
Each call gets the full instruction, output and depth limits. The storage limit covers everything that the session keeps.
After a VBA error that nothing handled, the session goes on with the state that the error left. A policy stop or a defect ends it. `Session.close` runs no user code and reports the objects that were still alive.

### A session with a host

An application implements the trait `Host` ([host.blood](../pkg/runtime/host.blood)): the global names it offers, `invoke`, `invoke_named` for named arguments, and the release of a handle. `HostValue::Array` carries 1D arrays across the boundary (including COM `_NewEnum` for `For Each` over host collections), and `InputBox`, `MsgBox`, `Load`, `Unload`, `Date`, `Now`, `Time`, and `Timer` route to root `"VBA"` when offered.
`compile_project_for_host` takes those names (and any attached `TypeLibrary` tables, such as `host.word_type_libraries()` and `host.excel_type_libraries()` generated from official Microsoft JSON snapshots), so that `ActiveDocument`, `ActiveSheet`, `Word.Document`, `Excel.Worksheet`, and Office/COM enum constants compile under `Option Explicit`. `Session.open_with_host` checks the names and returns a `HostSession`, whose `call_entry` and `close` work like those of `Session`. `close` also gives the host back.

The VM never calls the host. It stops with a typed request, the `HostSession` asks the host, and the VM goes on with the reply. The VM is the same with and without a host, and a host cannot enter a session that runs.

| Host answer | Effect | Code | Visible to `On Error` |
|---|---|---|---|
| Value or object | The instruction completes. One handle has one object, so `Is` compares host objects | | |
| `VbaError` | A VBA error with the number of the application, such as 4608 | `VB4` and three digits, else `VB4999` | Yes |
| `Denied`, `UnknownRoot`, `UnknownMember` | Policy stop | `VB4001` | No |
| `StaleHandle`, or a handle of another session | Policy stop | `VB4002` | No |
| `InvalidArgs`, or an argument that cannot cross | Missing feature | `VB4003` | No |
| More requests than `Limits.max_host_requests` | Policy stop before the host is asked | `VB5006` | No |

Names that reach the system, such as `Shell`, `CreateObject` or `Kill`, compile in a program for a host and go to it as global names. The host denies them when they run.
A handle goes back to the host when the last variable lets go of it. An uncaught error, a stop and `close` give back all that are left. The codes below `VB4005` are only used here: an uncaught VBA error with a number from 1 to 4 gets `VB4999`.

### Lent texts

`run_entry` takes its texts as owned strings. `run_entry_lent` takes borrowed bytes instead, and the program reads them where they are ([lent.blood](../pkg/runtime/lent.blood)). `vb run --arg-file` maps a regular file of 256 KiB or more and lends the map, so a 50 MB log is never copied. Pipes, devices and small files are read as before.

- A String slot of the VM can stand for a lent text. A `ByVal` parameter and an assignment share it. VBA never changes a text in place, so a write only replaces the text of one slot. `Len`, `Left`, `Right`, `Mid` and `InStr` of a declared String read it in place. A Variant, a field, an array element, a printed line and the other library functions get a copy.
- Storage and instructions count as if each slot had its own copy. Every limit stops the same program at the same place.
- The bytes need not be checked in advance. `InStr` finds the needle and learns in the same pass whether the text is ASCII ([scan.blood](../pkg/runtime/scan.blood)). In ASCII text a byte offset is also the position in UTF-16 units.
- After the run the engine checks the rest. A text that is not UTF-8 gives no outcome, only its index. The program cannot have shown anything before that, because its output is part of the outcome.

While a program runs, another program must not shorten a mapped file. The system then stops `vb` with a bus error, as it does with any program that maps files.

## Target profile

The profile describes the program being interpreted. Keep it separate from the platform that runs Blood.

| Field | Owner | Example |
|---|---|---|
| Dialect and version | Grammar and semantic rules | VBA 7.1 |
| Target OS and width | Conditional symbols and type aliases | Windows, 64 bits |
| Locale and comparison mode | Conversion and collation services | en-US, binary by default |
| Project references | Binder | Approved host library names and signatures in priority order |
| Module options | Per-module binder state | Explicit, Base, Compare and Private Module |
| Clock, zone and random state | Session services | Fixed instant and seed for a repeatable test |
| Allowed operations | Embedding application | Debug output to memory only |

Resolve version and target once. Build a typed rule table. Keep per-module options out of global state.
Use [Microsoft's conditional compilation rules](https://learn.microsoft.com/en-us/office/client-developer/shared/compatibility-between-the-32-bit-and-64-bit-versions-of-office) for the selected environment.
VBA7 and Win64 answer different questions. Test 32-bit VBA7 explicitly. Long is 32 bits even when LongPtr resolves to 64 bits.
Never derive target arithmetic from the native pointer width. Use synthetic pointer-sized numbers in portable tests. Never expose host addresses.

### Dialects and targets

`Profile` ([profile.blood](../pkg/runtime/profile.blood)) names the dialect, the target and the locale. There is one lexer, one parser, one compiler and one VM, and they ask the profile where a rule differs.
The two locales write numbers alike, and the engine has no dates yet. So `--locale` changes nothing so far.

| Rule | `vba71` win64 | `vba71` win32 | `vba6`, `vb6` | `vbscript` |
|---|---|---|---|---|
| `LongPtr` | LongLong, VarType 20 | Long, VarType 3 | Refused | No types |
| `LongLong`, `CLngLng`, `5^` | Yes | Refused | Refused | No |
| `Declare` | Needs `PtrSafe` | With or without it | Refuses `PtrSafe` | No |
| `VBA7`, `Win64` in `#If` | 1, 1 | 1, 0 | 0, 0 | No `#If` |
| Target without `--target` | win64 | | win32, and nothing else | win64 |
| Files | Modules, Office files | Modules, Office files | Modules, and `.vbp` for `vb6` | One script |

A feature of another profile gets `VB2140`, and VBA syntax in a script `VB2011`. Both are errors of the source.
These points come from Excel, and the cases in `tests/conformance/profile` check them: the built-in constants are 1 and not True, a name without a value is 0, and `2^3` without a space is an error in 64-bit VBA because `2^` is a LongLong. A LongLong becomes a Long or an Integer only through `CLng` or `CInt`, else the program does not compile.
A `Declare` compiles. Its call stops the program with `VB4001`, outside of `On Error`.

### VBScript

[script.blood](../pkg/engine/script.blood) holds what a script does in another way. The statements outside of procedures become one procedure, their variables become module-level variables, and each `Class` block becomes a class module.

- Every value is a Variant. Only literals compare as the type they are written in: `n = "5"` is True for the number 5, and `n = s` is False when `s` holds the text.
- `Dim` counts for its whole procedure. A variable without `Dim` exists from the moment the script gives it a value.
- An unknown name is an error of the running script: 500 under `Option Explicit`, else 13. A wrong number of arguments is Error 450, and a call on Nothing is Error 424.
- A plain variable is read when an operator or a call uses it, after the operands behind it have run. `-2 ^ 2` is 4.
- `WScript.Echo` writes a Boolean as -1 or 0. No other member of `WScript` exists here.
- A procedure releases its variables from the last to the first. When the script ends, the objects that are left end in the order in which they were made, those in a cycle too.
- `Err` has the texts of VBScript for all its error numbers up to 1058.

### Visual Basic 6 projects

[formats/vbp](../formats/vbp/vbp.blood) reads the project file. The CLI then reads its modules and classes. A module path must stay inside the folder of the project: absolute paths, drives, network paths, `..` out of the folder and symbolic links are refused before anything is opened.
Forms, controls and references are listed and not loaded. A project that starts with a form does not run, unless `--entry` names a procedure. `CondComp` gives constants to `#If`. Files that are not UTF-8 are read in code page 1252.

## From input to bound procedures

### Physical and logical lines

Follow the [MS-VBAL lexical rules](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/71e79228-eb45-4f81-8c0d-a224b72a0e47).
Decode with a known encoding and keep a mapping back to the original bytes. A span contains a module ID and two byte offsets.
Report line and column as one-based positions. Document whether a display column counts UTF-16 code units or Unicode scalars and test non-ASCII lines.

Join continued statements only in valid positions. A logical line can map to multiple physical segments.
Handle conditional compilation with its own symbol environment. Preserve spans for inactive branches, but exclude their ordinary declarations from binding.
Reject unmatched directives and bound the nesting depth. Test an inactive branch containing a declaration that is illegal on the selected target.

Tokenize names with their source spelling. Use a separate case-insensitive lookup key and retain type suffixes.
Start with a documented ASCII subset and diagnose unsupported identifiers until the target's locale rules have tests.
Distinguish date delimiters from numeric suffixes. Test escaped quotes, bracketed names, hex and octal literals, comments, labels and named arguments.

### Parser and binder

Create a compact syntax arena indexed by node ID. Keep spans on expressions and statements.
The parser must preserve ambiguous forms until names are known.
For example, `a(i)` could select an array element, call a function or invoke an object's default property.
A parenthesized expression can force a temporary even if its child is a variable.
Keep omitted arguments in their original positions and distinguish `:=` from a statement separator.

| Pass | Output | Required failure case |
|---|---|---|
| Headers | Modules, options, conditional symbols and references | Duplicate module name |
| Declarations | Scope tables and procedure signatures | Conflicting declarations differing only by case |
| Name lookup | Resolved IDs or an explicit late-bound access | Undeclared use with Option Explicit |
| Type analysis | Result types, coercions and writable locations | Wrong type for a direct ByRef argument |
| Flow analysis | Labels and valid statement successors in each procedure | A jump to a label in another procedure |
| Lowering | Constants, procedure bodies and source maps | A supported expression with an unsupported operation |

Implement implicit declarations only when the selected rules allow them. Check `Dim x, y As Long` by looking at each declarator.
Test module shadowing and references with the same member name. Bind a function's result slot separately from its procedure ID.
Reject duplicate or ambiguous entry points before creating a session. Defer late-bound member lookup to runtime.

## Bytecode and execution

Start with a typed register instruction set modeled on Blood's own `bawk2` interpreter. Leave binary encoding and serialization out of the initial implementation.
Use typed register banks (`i_regs` for unboxed signed integers/booleans, `f_regs` for unboxed IEEE floats, `s_regs` or unified string pool handles for strings, and `v_regs` for tagged `Variant` / object / array values) so hot numeric VBA loops run unboxed while dynamic Variant code stays exact.
Represent addresses as checked indices into VM-owned tables. Keep program counters local to a procedure.

| Instruction family | Effect and validation |
|---|---|
| Const, Move, LoadLocal, StoreLocal | Load one constant or register/slot, apply the target slot's conversion on store, check every bank and register index |
| Address, ReadRef, WriteRef | Create or use a managed location with a checked lifetime |
| Convert, Unary, Binary | Operate on typed unboxed registers or tagged Variants in source order and return a result or raise a VBA error |
| Jump, JumpIfFalse | Jump to a verified instruction boundary within the procedure |
| Call, Return | Check arity, reference modes and result type against the bound signature |
| GetMember, PutMember, Invoke | Pass an object handle and ordered arguments through the host or class interface |
| SetHandler, Resume, Raise | Use procedure-local error state and source statement metadata |
| Print, Halt | Send a bounded output event through the typed host effect or finish the top-level invocation |

A proposed lowering of `Debug.Print "Hello, Visual Blood"` is below.

```text
procedure Main, locals 0, s_regs 1
  statement 0, source line 4, normal successor 2
  0  ConstStr   s0, k0
  1  PrintLine  s0
  2  ReturnVoid
constant k0 = "Hello, Visual Blood"
```

The verifier walks every instruction and reachable basic block, checks bank-qualified register bounds, constant indices, call targets, jump targets, handler entries and fall-through past the last instruction.
Check out-of-range operands even in unreachable instructions. Reject illegal handler entries, invalid call targets and invalid bank conversions.
Keep a test for each rejection. The public API accepts only verified code. Build and verify again if a later optimization changes instructions.

A frame holds its procedure ID, instruction pointer, register bank bases, result register, error state and call-site statement.
Each dispatch decrements an instruction budget. Charge native or host operations separately for work that a single instruction can start.
Grow frames explicitly. Invalid operand types in verified code indicate an engine defect unless a dynamic Variant operand legitimately requires runtime conversion.

## Values and operations

Use [MS-VBAL value types](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/c86480b2-aef2-4488-b177-f55e13cc51f2) and [Microsoft's conversion reference](https://learn.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions).
Record the declared slot type and the current runtime subtype separately. A Variant can change its contained subtype over time.

| Representation | Required behavior | Minimum boundary tests |
|---|---|---|
| Empty, Null, Error | Separate tagged values with context-dependent coercion | Empty in arithmetic and text, Null comparison, CVErr as data |
| Missing | Preserve omission for an eligible optional argument | Omitted, explicitly Empty and supplied values |
| Boolean | Numeric True converts to −1 and False to 0 | Bitwise operations and mixed Boolean comparisons |
| Byte, Integer, Long, LongLong | Unsigned 8 and signed 16, 32 or 64 bits as allowed | Both ends, overflow, minimum negation and target restrictions |
| Single and Double | Round at the required precision | Narrowing, exponent literals, division and negative zero |
| Currency | Signed 64-bit value scaled by 10,000, with checked intermediates | Rounding ties and limits at four fractional digits |
| Decimal | Variant subtype with explicit sign, coefficient and scale | Negative values, preserved scale and overflow |
| Date | OLE date representation plus conversion functions | Epoch, fractional days, pre-epoch dates and invalid input |
| String | Length-delimited UTF-16 code units | Embedded NUL, surrogate pair, split pair, empty and fixed length |
| Object | Null reference for Nothing or a typed handle | Identity versus value, missing object and default member |
| Array | Per-dimension bounds, element type and allocation state | Negative lower bound, erased array and out-of-range index |

Define one operator table indexed by operator, operand types and dialect rules. Record result type, widening, Null handling and failure kind.
Distinguish declared arithmetic from Variant promotion. Apply assignment conversion after expression evaluation.
In [Microsoft's overflow example](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/overflow-error-6), two Integer operands can overflow before assignment to a Long.
Check multiplication with one explicit Long to demonstrate the difference. Do not let the Blood compiler fold untyped host constants on VBA's behalf.

Add tests for real division, integer division, Mod with negative operands, exponent precedence, bitwise logic, eager operand evaluation and `+` versus `&`.
Keep language comparisons independent of identifier lookup. Record locale, calendar and comparison mode for text and date cases.
Implement `Len`, `Left$`, `Mid$` and `Right$` against VBA string units. Keep any byte-oriented forms behind separate tests.

### Arrays

An array is a value: `VbaValue.Arr` with its elements, the bounds of each dimension and the type of the elements ([array.blood](../pkg/runtime/array.blood)). A declared array is a variable that holds one from the start. A Variant, a field, an item of a Collection or an element of another array can hold one too. The first dimension varies fastest, in memory and in `For Each`.

- An assignment copies the array. A `ByRef` parameter shares it, also when it is a Variant.
- A declared array takes only an array with the same type of elements. In VBScript it takes no other value at all.
- A `ValuePlace` names a variable and up to 3 offsets into arrays inside of it ([array_ops.blood](../pkg/runtime/array_ops.blood)). A reference holds the same path, so `Bump v(1)(2)` changes the element where it is. Every use checks the path again, because the array can have changed.
- `ReDim Preserve` changes only the last upper bound. All other changes raise Error 9 and keep the array. `ReDim` with bounds that hold no element also raises Error 9, and the old array is gone.
- Elements that are numbers or Booleans of a declared array (`Byte()`, `Long()`, `Double()`, etc.) are read and written directly by the main loop in unboxed form.
- An array declared with `As New` makes the object of an element when the element is read or passed on. `For Each`, a copy of the array and `Set` do not make one. `Erase` ends the objects, and the next read makes new ones.

### The main loop and `step`

Two layers run instructions. `run_fast` completes the common ones: numbers, jumps, references to variables and elements, texts below 256 bytes, Variants that hold a number, and calls. Before an error, a limit or a rare case it changes nothing and stops, and `step` runs that one instruction with all rules. So every error has one implementation.

A frame is one of four kinds. A call with only whole numbers is opened in the loop itself. Frames with other numbers and references follow, then frames with texts and Variants. Frames with arrays or with objects of a declared type stay with `step`. The reference bank keeps spare registers, as the number banks do, so a call does not resize it ([fast_ops.blood](../pkg/runtime/fast_ops.blood)).

### Order of calls

64-bit VBA computes with the registers of the floating-point unit, which a call does not keep. So some calls run before the rest of the expression, from left to right ([compile_order.blood](../pkg/engine/compile_order.blood)):

- calls in the right operand of a floating-point operator or comparison: `D(1) * D(2) + D(3) * D(4)` runs 2, 3, 4, 1
- calls in an argument that is not the last parameter, or that goes to a `ByRef` parameter of a declared type
- an operator with a Variant is no floating-point operator, and `Debug.Print` keeps the plain order

The other calls follow in the usual order. An element of a Double or Single array, or of an array in a Variant, gets its index before the value. VBScript and 32-bit targets go from left to right.

### Optional parameters

The compiler puts the arguments of a call in the order of the parameters and fills the gaps ([compile_args.blood](../pkg/engine/compile_args.blood)): with the default of the parameter, else with the default value of its type. A Variant without a default gets the error "parameter not found" of COM, for which `IsMissing` looks. The value goes on through other Variant parameters. It reads as `Error 448`, but `CVErr(448)` is another value.

### Random numbers

`Rnd` keeps a state of 24 bits in the VM, so it goes on between the calls of a session. The next state is `(state * 1140671485 + 12820163) mod 2^24`, and the result is the state divided by 2^24. The first state is `&H50000`. `Rnd(0)` repeats the last value. `Rnd(n)` with a negative number takes its state from the bits of `n` as a Single. `Randomize n` mixes the upper 32 bits of `n` as a Double into the upper 16 bits of the state. Every value was compared with Excel ([math.blood](../pkg/runtime/math.blood)).

### Patterns and text comparison

`Like` compares UTF-16 units, and bytes when both texts are ASCII ([pattern.blood](../pkg/runtime/pattern.blood)). A list without an end raises Error 93 only when a unit has to match it. The steps of a match count against the instruction limit.
`vbTextCompare` treats the 973 letter pairs of `UCase` as equal and nothing else, so `ß` is not `ss` ([text_compare.blood](../pkg/runtime/text_compare.blood)). The search reads the text where it is and folds a letter only when it compares it.

## Native programs

`vb build` translates the verified program into Blood source, and the Blood compiler makes an executable from it. The result has no lexer, parser, compiler, verifier or interpreter loop, and it needs neither `vb` nor `blood` to run. It takes `--arg`, `--arg-file`, `--max-instructions` and `--max-storage-bytes`, and gives the output, messages and exit codes of `vb run`.

| Part | What it does |
|---|---|
| [pkg/codegen](../pkg/codegen/codegen.blood) | Takes a `VerifiedProgram` and gives the source files as texts. It has no capabilities, and the same program always gives the same text |
| [native.blood](../pkg/runtime/native.blood) | What generated code calls for texts, Variants, arrays, objects and errors. It uses [the functions of the interpreter](../pkg/runtime/instructions.blood), so each rule has one implementation |
| [pkg/launch](../pkg/launch/launch.blood) | Arguments, mapped files, output and exit codes, for `vb run` and for native programs |
| [build.blood](../apps/cli/build.blood) | Writes a temporary workspace, runs `blood build`, and puts the executable in its place in one step. After an error there is no output file |

The generated package `vba_prog` declares `caps: []` like the engine. Only the small `app_main` around it reads arguments and files.

Each procedure becomes a function. Longs, Integers, Booleans and Doubles are variables of that function, and calls between procedures are calls of Blood functions. The code shows the source line above each statement:

```blood
/// `Sum`
fn vba_Sum(mut rt: engine.Native, n0: i32) -> i32 {
```

- A procedure on numbers alone needs no frame in the engine. A call of it only counts its depth and its storage. If it calls nothing either, it counts instructions in a variable.
- Loops and branches come back from the jumps of the bytecode ([flow.blood](../pkg/codegen/flow.blood)). A jump out of several loops sets a variable that the loops around it look at.
- A procedure with `On Error` or `Resume`, or with a `GoTo` into a loop, becomes a loop over numbered steps, because an error can go on at any statement.
- A procedure of more than 250 instructions is cut into several functions that share a struct with its numbers. The Blood compiler refuses functions of more than about a thousand statements.
- The budget holds as in the interpreter. Instructions that cannot fail count together, and a stop still names the line of the first instruction behind the limit.
- Members that are found at run time, `Class_Terminate` and event handlers have a frame that the engine opened. The generated `settle` runs them between two instructions, in the order of the interpreter.

`vb build` needs the Blood compiler on `PATH` and the source of the engine. It looks for `pkg/engine` above the program `vb` and above the current folder, or takes the folder in `VB_ENGINE_DIR`. Exit 1 stands for a build that failed for such a reason. An error in the program gives the message and the exit code of `vb run`.

## Aliasing and error handling

A location identifies a living slot or array element by owner ID, generation and index. Never keep a borrowed Blood pointer across a reallocating operation.
Use [ByRef rules](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/byref-argument-type-mismatch) to decide whether the caller's location is eligible.
Pass a separate slot for `ByVal`. A copied object reference still designates the same object.
For a forced expression, create a temporary and discard it on return. Test two arguments that alias one variable and nested calls through the same reference.
Track active array references while resizing and compare the result with Office. Invalidate stale handles before reuse.

For errors, store the enabled handler mode and the active handler flag separately in each frame.
Keep the runtime's visible `Err` data distinct from that frame state. Record the failing statement and its legal resume targets before transferring control.

1. Restore the operand stack to the statement boundary. Release temporary values exactly once. Preserve visible side effects that already occurred.
2. Dispatch to the current frame's enabled and inactive handler. For inline resume, continue at the correct statement successor.
3. If the frame cannot handle the error, unwind to the caller and consider its call statement. Do not re-enter an already active handler.
4. Implement retry, next and labeled resume using statement metadata. Test a same-line colon, a loop header and an error inside a called procedure.
5. Compare `Err.Clear`, `On Error GoTo 0`, normal procedure exit and a fresh error with [Microsoft's On Error](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/on-error-statement) and [Resume](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/resume-statement) behavior.

## Objects

An object lives in a slot of the VM with a generation number, its fields and its arrays. Var registers, fields and array elements count as references. When the count reaches zero the object waits in a queue, and the main loop settles the queue before the next instruction.
Settling runs `Class_Terminate` in a frame of its own and then releases the fields. It never recurses, so a long chain of objects is safe. Objects in a cycle stay until the session ends, as in VBA, and count against the storage limit.
The compiler ends each statement by releasing its temporaries, so an object that nothing keeps ends before the next statement.

These rules come from Excel. The cases in `tests/conformance/classes` check most of them.

- When `Class_Initialize` fails, the object ends without `Class_Terminate`.
- An error that leaves a procedure ends its objects first. The handler then sees the error, whatever `Class_Terminate` did to `Err`.
- An error cannot leave `Class_Terminate`. It stops the program even under `On Error Resume Next`.
- A call evaluates its arguments first and its object last. `Property Let` evaluates the new value before both, or after the arguments when the call is late bound.
- A late-bound call passes a variable to a `ByRef` parameter only when the types are equal. Other variables raise Error 13, and other expressions pass a converted copy.

If the declared type of an object is a class, its members are bound at compile time. Otherwise `CallMember` looks the name up at run time.

### Static variables, default members and Collection

A `Static` variable is a module-level variable that only its procedure can name. In a class module it is a hidden field, so each object has its own.

`VB_UserMemId = 0` marks the default member. The compiler puts `PlainValue` where an object is used as a value, and the instruction reads that member. A member that runs VBA code opens a frame, and the instruction runs again when it returns. So nothing recurses, and a default member that names itself ends at the instruction limit.
Arguments behind a member without parameters go to the default member of its result, as in `shelf.Books(1)`.

`Collection` is a class of the engine ([collection.blood](../pkg/runtime/collection.blood)). These rules come from Excel, and the cases in `collection`, `foreach` and `defaults` check them.

- Keys do not depend on case, and `ß` equals `ss`. A number that is no whole number rounds before it selects an item.
- `For Each` knows the next item, not the current one. An item that joins behind the last one is not visited, and removing the next item moves on to the one behind it.
- The loop does not keep the collection of a variable alive. It ends when the variable lets go of it.
- An array is locked while a loop runs over it, also one in a Variant. `ReDim`, `Erase` and another value for the variable raise Error 10. A script ignores the other value without an error. The loop sees changes of elements. `Exit For` unlocks it. `GoTo` out of the loop does not, until the procedure ends.
- Behind the last item the loop variable is Empty or Nothing.
- `v = object` stores the default value, and keeps an object if that value is one. `object = v` calls Property Let, which gets an object as it is when its parameter is a Variant.

### Events

A source keeps its listeners in the order in which their `WithEvents` variables were set ([events.blood](../pkg/runtime/events.blood)). `RaiseEvent` evaluates its arguments once, even without listeners, and then runs one handler after the other. A `ByRef` change reaches the next handler and the source.
The list may change while an event runs. A listener that leaves is not called any more. One that joins, or is set again, has its turn at the end. A listener whose `Class_Terminate` runs gets no events.
An error cannot leave a handler, as with `Class_Terminate`. Handlers run in ordinary frames, so events that raise events end at the limit on call depth.

## Library and lifetime

Keep each intrinsic's signature next to its tests. Bind required and optional arguments before invoking its implementation.
Start with pure numeric and string functions. Inject clock and random sources for deterministic tests.
Keep IO-dependent functions behind host permissions. An unavailable intrinsic should give a precise diagnostic before execution where possible.

Track references held by locals, fields, arrays, temporary values and external handles. Use stable IDs with generations.
Measure the order of initialization and termination in a real class test before promising event order.
Release host resources on explicit session close even when object graphs contain cycles.
Never let cleanup run unbounded user code after a policy stop. Report outstanding references in debug tests.
