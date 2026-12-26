# Architecture and Naming Decisions

## TL;DR

Visual Blood keeps its core compiler, bytecode VM, and Office file readers at `caps: []` so untrusted macros cannot touch the operating system.
All host access (Word, Excel, clock, `CreateObject`) goes through one narrow `Host` interface modeled on COM `IDispatch`, exposed over the C and Rust ABI for F-Office.
Before introducing or changing any public interface, non-standard name, or sandbox boundary, stop and ask the owner first.

## Rule: When to ask the owner first

Stop and ask the owner before making a change in any of these areas:

1. **Public interfaces:** adding, renaming, or changing functions, structs, traits, enums, or callbacks in [visualblood.h](../bindings/c/include/visualblood.h), [bindings/rust/src/lib.rs](../bindings/rust/src/lib.rs), `bindings/wasm/`, CLI subcommands/flags, or the embedding `Host` interface.
2. **Non-standard or coined names:** inventing a name that is not an established Microsoft VBA/COM/Office term, a Blood language term, or a plain systems term. Do not invent wrapper suffixes (`*Bridge`, `*Manager`, `*Adapter`, `*Handler`), meme labels, or internal milestone codes in public APIs or public docs without approval.
3. **Sandbox boundary (`caps: []`):** adding any OS capability to `pkg/engine`, `formats/ovba`, `formats/vbp`, or `pkg/codegen`, or exposing host-side OS access (`Shell`, `FileSystemObject`, Win32 `Declare` calls) by default.
4. **Error codes and VBA semantics:** adding new `VBxxxx` diagnostic ranges, changing exit codes, or intentionally diverging from Microsoft VBA 7.1, VB6, or VBScript behavior.
5. **Host object model scope:** deciding which Word, Excel, or COM automation objects to support next.

When asking, show the exact proposed name or signature, say whether a Microsoft VBA/COM standard name already exists, and list the alternatives plainly.

## Recorded Decisions

### 1. Public naming and anti-slop cleanup (2026-12-25)

**Rename or remove:**
- **`HostBridge` → `Host`** (C: `vb_host`, Rust: `trait Host`). The application embedding VBA is a host, not a "bridge".
- **`HostCallKind` → `InvokeKind`** with COM `INVOKEKIND` names (`Method`, `PropertyGet`, `PropertyLet`, `PropertySet`), matching Microsoft's `IDispatch` terminology.
- **Internal milestone codes (`P00`–`P14`, `R01`, `R02`, `F11`–`F15`) in public docs:** remove them from reader-facing documents such as [PERFORMANCE.md](PERFORMANCE.md) and [COMPATIBILITY.md](COMPATIBILITY.md) and replace them with plain descriptive names.
- **"12 cursed probes" / `"100% Faithfully Cursed"`:** rename to **VBA quirk probes** and plain pass wording in [compare.py](../tools/diff/compare.py) and docs.
- **VM frame tier names `Whole` / `Plain` / `Full` in `pkg/engine/vm.blood`:** rename to concrete descriptive names (`NumericFrame`, `FastFrame`, `GeneralFrame`) during the VM optimization pass.

**Keep as-is:**
- Product and tool names: `Visual Blood`, `vb`, `vb98`, `vbgrep`.
- Embedding wrapper names: `Engine`, `Session`, `Limits`, `Status`, `Failure`, `OfficeProject`, `vb_result`, `vb_limits`.
- Compiler and sandbox codes `VB0002`–`VB5004`, while VBA runtime errors continue to report real Microsoft `Err.Number` values (`6`, `9`, `13`, `91`, and so on).

### 2. Core engine boundary and F-Office embedding (2026-12-25)

- **Pure language core (`caps: []`):** `pkg/engine`, `formats/ovba`, `formats/vbp`, and `pkg/codegen` stay free of filesystem, network, clock, and process capabilities. Untrusted `.xlsm`, `.docm`, `.bas`, `.cls`, and `.vbs` inputs stay safe by default.
- **One verified IR for both VM and native AOT:** every language feature (such as `Byte`, `Date`, `Currency`, `Enum`, `Type`, `Option Compare`) must work identically in both `vb run` (VM) and `vb build` (native AOT) and be backed by real Microsoft Excel / `cscript.exe` observations.
- **Host integration over C/Rust FFI:** expose `Host` (`vb_host` / `trait Host`) across the C ABI and Rust crate so F-Office (Rust) links `libvisualblood` directly and wires live Word and Excel document objects without hardcoding Office inside `pkg/engine`.
- **Pluggable `CreateObject` in the host layer:** keep pure in-memory automation objects (`Scripting.Dictionary`, `VBScript.RegExp`) separable from OS objects (`WScript.Shell`, `FileSystemObject`), so safe objects work even in WebAssembly while dangerous OS objects stay denied by default.
- **Runtime split:** split a small `pkg/runtime` package out of `pkg/engine` so `vb build` compiles native executables without copying the lexer, parser, compiler, and VM source tree.

### 3. In-the-wild macro corpora and split discipline (2026-12-25)

- Real-world macro corpora are curated in `f-dataset` across three datasets (`f-office-docm`: 1,000 active files [672 visible, 163 validation, 165 holdout], `f-office-xlsm`: 416 files, `f-office-vba-source`: 750 files; 2,166 verified files total), grouped by source repository or domain into `visible` (~70%), `validation` (~15%), and `holdout` (~15%) splits.
- Use only the `visible` split for failure diagnosis and feature ranking. Keep `validation` and `holdout` unopened during development.
- Never commit third-party wild files into Git, and never execute untrusted wild macros in Microsoft Office. Turn discovered gaps into small clean-room test cases and capture those in isolated reference sessions.

### 4. Brand, accounts, and publishing (2026-12-26)

- **Canonical repository and releases:** `https://github.com/f-hq/visualblood` (`v0.1.0` live; `.github/workflows/release.yml` publishes release assets and OIDC-trusted packages on `release: [published]`, environment `release`).
- **Reserved GitHub org:** `https://github.com/visualblood` (defensive brand reserve; active development stays under `f-hq/visualblood`).
- **Web playground:** `https://vb.f-office.org` (Cloudflare Pages).
- **crates.io:** `visualblood` (`https://crates.io/crates/visualblood`, live at `0.1.0`, OIDC trusted publishing enabled for `f-hq/visualblood` / `release.yml` / `release`).
- **npm:** `visualblood` (`https://www.npmjs.com/package/visualblood`, live at `0.1.0`, OIDC trusted publishing enabled for `f-hq/visualblood` / `release.yml` / `release`).
- **Skipped for now:** PyPI (no Python package planned) and NuGet.

### 5. Data-driven `TypeLibrary`, `Host.invoke_named`, and Host-routed clock/dialog calls (2026-12-26)

- **Generic `TypeLibrary` in `Profile` (zero hardcoded Office logic in the compiler):** `Profile` carries a list of `TypeLibrary` tables (`name`, global roots, object type names, and enum/constant definitions). The compiler resolves qualified (`Word.Document`, `Office.IRibbonControl`, `WdStyleType.wdStyleTypeParagraph`) and unqualified (`Document`, `wdReplaceAll`, `ActiveDocument`) names through that one generic table.
- **Official Microsoft type library data (`--host word` / `TypeLibrary::Word`):** extract Word (`MSWORD.OLB`), shared Office (`MSO.DLL`), and Scripting (`scrrun.dll`) type names, globals, and exact `Wd*`/`Mso*` enum values from real Office installations into compact data tables, loaded opt-in via `--host word` in the CLI and `TypeLibrary::Word` in Blood/C/Rust (default stays standalone pure VBA).
- **Additive `Host.invoke_named`:** keep existing `Host.invoke` unchanged for positional calls, and add an optional `invoke_named` method/callback passing `(name, value)` pairs (matching COM `IDispatch::Invoke` named arguments; defaults to `Unsupported` when not overridden).
- **Host-routed `Date`, `Now`, `Time`, `Timer`, and `MsgBox`:** keep `pkg/runtime` and `pkg/engine` at `caps: []`; allow all five to pass `vb check` and dispatch them through `Host` at runtime (denied with `VB4001` by default when no host handles them, while an embedding host such as F-Office may opt in).

### 6. Blood 0.0.23, host arrays/enumeration, Office runners, UserForms, and cross-platform releases (2026-12-26)

- **Blood `0.0.23` upgrade:** pin workspace and all lockfiles (`package.lock`, `apps/vb98/package.lock`, `apps/vb98-native/package.lock`) to Blood `0.0.23`, using explicit trait-qualified calls (`engine.Host.*`), `ui.engine.SemTree.name_bytes`, `v1/pkgs/` cache paths, and `.exe` temp output handling on Windows.
- **`HostValue::Array` and `For Each` over `Host`:** allow arrays to cross the `Host` boundary as `HostValue::Array`, and support `For Each` iteration over host collections via standard COM `_NewEnum`.
- **Office host runners (`open_office_with_host` / `run_office_with_host`):** expose convenience APIs for opening and running Office macro containers (`.xlsm`, `.xlam`, `.docm`, `.dotm`) directly against a `Host`.
- **Host-routed `InputBox`:** allow `InputBox` through `Host` alongside `MsgBox` and clock calls while keeping `pkg/runtime` and `pkg/engine` at `caps: []`.
- **UserForm code module loading:** load MS-OVBA `Form` modules as `.Class` modules with `Attribute VB_Name` and `Attribute VB_PredeclaredId = True` (preserving existing attributes) so default-instance references and `Dim f As MyForm` resolve cleanly; `vb inspect` continues to note that form UI layout is not read.
- **Official Office type libraries:** cover `Word`, `Office`, `Scripting`, `RegExp` (`VBScript_RegExp_55`), `VBIDE`, `MSForms`, `Excel`, `MSXML2`, and `WinHttp` via reproducible generated tables outside `pkg/runtime` and `pkg/engine`.
- **Cross-platform release builds:** expand `.github/workflows/release.yml` to publish artifacts for all four Blood `0.0.23` platforms (`linux-x86_64` with `visualblood.wasm`, `linux-aarch64`, `macos-arm64`, and `windows-x86_64` DLL + import lib) alongside `SHA256SUMS.txt`.

### 7. Alpha mode and in-place ABI cutovers (2026-12-26)

- **Alpha mode (`0.x`):** Visual Blood is in alpha. Hold `VB_ABI_VERSION = 1` and do not accumulate legacy compatibility shims (`*_with_host` / `*_with_host_options` sprawl) until the ABI is declared stable.
- **Cut over cleanly in place:** evolve `visualblood.h`, `bindings/c`, and `bindings/rust` directly to the cleanest long-term shape (e.g., `struct_size`, `max_host_requests`, cancel flag, `VB_HOST_VAL_MISSING`, structured diagnostics) and ship matched headers, libraries, and crates together per release.
- **View-locked VBA projects (`CMG`/`DPB`) match Word and Excel:** allow compiling and running view-locked (`CMG`/`DPB`) projects without a password (suppressing source snippets in diagnostics), while keeping source inspection/export (`vb inspect`) gated by the VBA project password (verifying a provided password against `DPB`). Encrypted Office files (document open password) remain unreadable without the document password.

### 8. File and OS statements, typed host interfaces, and `ProgramInfo` (2026-12-26)

- **Compile all standard VBA file and OS statements (`caps: []` preserved):** the engine owns file numbers (`#1..#511`), positions, current folder per drive, normalized path handling, ANSI text encoding, print columns, `Dir` snapshots, and binary UDT record layout. Emit a single `FileCall { op, dst, args }` instruction using frame-stored waiting state so multi-round-trip operations (`Open`, `Input #`, etc.) share one VM/native mechanism.
- **Derived `ProgramInfo` (never stored):** compute `ProgramInfo { capabilities, handlers, macros }` directly from the verified instructions in one pass — including `Clock`, `Dialogs`, `FileSystem`, `Process`, `Environment`, `Settings`, `ComActivation`, and `NativeCode` (`Declare`), each with its first module and line. `ProgramInfo` informs consent UIs, `vb check`, `vb build`, and coverage reporting; runtime policy remains authoritative.
- **Narrow typed `FileSystem` host interface (12 calls):** `open`, `read_at`, `write_at`, `set_length`, `close`, `metadata`, `list`, `remove_file`, `rename`, `create_folder`, `remove_folder`, `set_attributes`. Keep it separate from COM `IDispatch` (`Host`). Hosts must apply the same file rules to object-model file entry points (`FileSystemObject`, `Documents.Open`, `SaveAs`).
- **Two kinds of refusal:** when no `FileSystem` interface is supplied, the first file host call stops with uncatchable `VB4001` (outside `On Error Resume Next`). When a `FileSystem` interface is supplied and refuses or cannot find a path, map the structured file error to normal catchable VBA errors (`53`, `70`, `75`, `76`).
- **No `System` interface yet:** compile, list in `ProgramInfo`, and always deny `Shell`, `Environ`, `SendKeys`, `AppActivate`, `MacScript`, settings (`GetSetting`/`SaveSetting`/`DeleteSetting`/`GetAllSettings`), and `GetObject` until an embedding host requires one.
- **Stage 1 first (deny-only):** fix `#` date-vs-file-number lexing, parse/bind all file & OS statements into `FileCall`, expose derived `ProgramInfo`, and deny at runtime before building in-memory VFS, binary `Get`/`Put`, and C/Rust `vb_file_system`.

### 9. Unified host events (`raise_event`) and document-module identity (2026-12-26)

- **Single entry point (`Session.raise_event` / `vb_session_raise_event`):** replace ad-hoc lifecycle special cases with `raise_event(source, event, args)`. Keep private event handlers (`Document_Open`, `Workbook_Open`, `Worksheet_Change`, `App_DocumentBeforeSave`, `CommandButton1_Click`) private to VBA callers, and keep `AutoOpen`/`Auto_Open` as normal macro calls (`session.call`). Opening a file never executes code automatically; the host decides.
- **Document module and host object are one object:** a document/sheet/form module instance holds its underlying host handle (`resolve_root(<module name>)`), so program members take precedence, unresolved members forward to the host handle, `Is` and host arguments share identity, and the handle is the module's event source. Each event-raising host object must keep one stable handle for the life of the session.
- **Host type on modules + event signatures in type libraries:** carry the module's host type (e.g. `Word.Document`, `Excel.Worksheet`, read from `Attribute VB_Base` by the Office loader) on `ModuleSource`, and store COM event names and parameter signatures (including `ByRef`) in the generated type library tables.
- **Re-entrant events without callback re-entrancy:** frame-stored waiting state allows a host to answer a pending request with `HostReply.Raise(event, token)` (followed by `resume(token, args)`) instead of calling back into the engine — supporting `Worksheet_Change`, `DocumentBeforeSave`, and `UserForm.Show` safely across C, Rust, and helper-process IPC. `ByRef` arguments (such as `Cancel As Boolean`) share one cell across all handlers and return in the event result.


