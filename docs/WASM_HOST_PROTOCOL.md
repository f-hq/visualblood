# Visual Blood WASM v6 Protocol (`visualblood.wasm`)

## TL;DR

`visualblood.wasm` (interface version `6`, alpha) has **zero WebAssembly host imports** (`WebAssembly.Module.imports(module) == []`).
It runs identically under `wasmi`/`wasmtime` on native CLI/desktop and native WebAssembly in browser Web Workers.
Office container inspection (`vb_wasm_inspect_office`) and session configuration use JSON; hot host calls and lifecycle events use a bounded little-endian **Binary TLV v1** stepped coroutine ABI.

## Exports

All multi-byte integers are little-endian. Any call may grow linear memory; callers must re-read `memory.buffer` after every export call. A WebAssembly trap poisons the instance.

### Memory & result slots
- `vb_wasm_version() -> u32` — returns `6`. During `0.x` alpha, wire additions cut over in place while keeping `vb_wasm_version() == 6` (pin consumers by Visual Blood commit SHA + `tlv_vectors.json`); version bumps begin once the protocol freezes.
- `vb_alloc(len: u32) -> u32` — allocates at least `max(len, 1)` bytes in linear memory, or `0` on OOM.
- `vb_free(ptr: u32, len: u32)` — frees a block from `vb_alloc` (`0` is a no-op).
- `vb_wasm_out_ptr() -> u32`, `vb_wasm_out_len() -> u32` — output payload (UTF-8 text/JSON or raw binary TLV) of the last call.
- `vb_wasm_diag_ptr() -> u32`, `vb_wasm_diag_len() -> u32` — UTF-8 diagnostic lines of the last call.

### Status & step codes
- `0` (`STATUS_OK`): success.
- `3` (`STATUS_INVALID`): invalid input, syntax/binding error, damaged Office container, or invalid session state.
- `4` (`STATUS_VBA_ERROR`): uncaught VBA runtime error (session remains usable).
- `5` (`STATUS_POLICY` / `LIMIT`): policy denial (`VB4001`, `VB4002`), cancellation (`VB5004`), or resource limit (`VB5001`–`VB5006`). Session ends.
- `6` (`STATUS_UNSUPPORTED`): unsupported feature (`VB29xx`, `VB4003`, unsupported code page).
- `70` (`STATUS_INTERNAL`): internal defect or OOM.
- `100` (`STEP_NEED_HOST`): returned only by `begin_call`, `begin_event`, and `step` when the VM paused for a host request. Read the TLV request from `out`, dispatch it, and call `vb_wasm_session_step`.

### Unified Office inspection
- `vb_wasm_inspect_office(data_ptr: u32, data_len: u32, typelib_flags: u32) -> u32`
  - Accepts `.docm`, `.dotm`, `.xlsm`, `.xlam`, or bare `vbaProject.bin` bytes.
  - `typelib_flags`: `0` = none, `1` = Word (`TYPELIB_WORD`), `2` = Excel (`TYPELIB_EXCEL`), `3` = Word | Excel.
  - Uses `allow_view_locked = true` so both unlocked and view-locked containers return full `ProgramInfo` without opening a session or executing any macro code.
  - On `STATUS_OK`, `out` holds UTF-8 JSON:

```json
{
  "schema_version": 1,
  "view_locked": false,
  "code_page": 1252,
  "project_name": "Project",
  "references": ["Word", "Office"],
  "modules": [
    {
      "name": "ThisDocument",
      "kind": "document",
      "host_type": "Word.Document",
      "controls": ["ComboBox1"],
      "source": "..."
    }
  ],
  "program_info": {
    "capabilities": [
      { "kind": "FileSystem", "module": "Module1", "line": 4, "detail": "Open" }
    ],
    "handlers": [
      { "module": "ThisDocument", "source": "Word.Document", "event": "Open", "proc_name": "Document_Open" }
    ],
    "macros": [
      { "module": "Module1", "name": "FormatDoc", "arity": 0, "is_function": false }
    ]
  },
  "compile_diagnostics": [],
  "notes": []
}
```

- When `view_locked` is `true`, `modules[i].source` is always `null` (never disclosed).
- Direct-runnable Word/Excel macros in `program_info.macros` have `arity == 0 && is_function == false`.
- If container extraction succeeds but VBA compilation fails, `inspect_office` still returns `STATUS_OK` with `modules`, `view_locked`, `program_info: null`, and `compile_diagnostics` populated.

### Hosted sessions (zero-import stepped ABI)
- `vb_wasm_session_open_office_hosted(data_ptr: u32, data_len: u32, config_ptr: u32, config_len: u32) -> u32`
- `vb_wasm_session_open_project_hosted(modules_ptr: u32, modules_len: u32, config_ptr: u32, config_len: u32) -> u32`
  - On `STATUS_OK`, call `vb_wasm_session_handle() -> u64`.
  - `config` JSON (all fields optional; `u64` fields accept JSON integers or decimal strings for JS `BigInt`):
    ```json
    {
      "typelibs": 1,
      "session_id": "1",
      "roots": ["ActiveDocument", "ThisDocument", "Application", "Selection", "VBA"],
      "doc_handles": {
        "ThisDocument": { "session_id": "1", "object_id": 1, "generation": 1 }
      },
      "limits": {
        "source_bytes": 0,
        "instructions": 1000000,
        "output_bytes": 0,
        "string_bytes": 0,
        "call_frames": 0,
        "max_host_requests": 10000,
        "max_file_requests": 16384
      },
      "capabilities": {
        "filesystem": false
      },
      "on_demand_bodies": false
    }
    ```
  - `limits.source_bytes` defaults to `8_388_608` (8 MiB, matching `vb check` / `vb run` and `ovba.Limits.max_output_bytes`) for `vb_wasm_inspect_office` and `vb_wasm_session_open_office_hosted` when omitted or `0`, and `1_048_576` (1 MiB) for `vb_wasm_session_open_project_hosted`.
  - `on_demand_bodies` defaults to `false` (strict whole-project compile). When `true`, procedures whose bodies fail to compile are isolated as runtime-error stubs (`VB2100`) and reported in `program_info.broken_procedures` so valid macros in the same workbook still run (matching Excel/Word on-demand procedure compilation).
  - `capabilities.filesystem` defaults to `false`: unless explicitly enabled, every file statement stops with uncatchable `VB4001` and `0x04 FileRequest` is never emitted.
  - Providing `doc_handles` upfront attaches `ThisDocument` / `ThisWorkbook` immediately so `vb_wasm_session_has_listener` works immediately with zero round-trips. If omitted, the first `begin_call` / `begin_event` lazily emits a `GetRoot("ThisDocument")` step first.
- `vb_wasm_session_program_info(session: u64) -> u32` — writes `ProgramInfo` JSON to `out`.
- `vb_wasm_session_attach_host(session: u64, root_ptr: u32, root_len: u32, session_id: u64, object_id: u32, generation: u32, owns: u32) -> u32`
- `vb_wasm_session_has_listener(session: u64, session_id: u64, object_id: u32, generation: u32, event_ptr: u32, event_len: u32) -> u32` — returns `1` or `0` (pure synchronous query, valid both when idle and while paused mid-run; scans live VM objects).
- `vb_wasm_session_begin_call(session: u64, entry_ptr: u32, entry_len: u32, args_ptr: u32, args_len: u32) -> u32` — `args` uses the packed length-prefixed UTF-8 format (`u32 len | bytes`). Returns `100` (`STEP_NEED_HOST`) or final `STATUS_*`.
- `vb_wasm_session_begin_event(session: u64, session_id: u64, object_id: u32, generation: u32, event_ptr: u32, event_len: u32, args_tlv_ptr: u32, args_tlv_len: u32) -> u32` — `args_tlv` is `EventArgsInput` TLV v1 (empty / `len = 0` for no args). Returns `100` (`STEP_NEED_HOST`) or final `STATUS_*`.
- `vb_wasm_session_step(session: u64, reply_tlv_ptr: u32, reply_tlv_len: u32) -> u32` — supplies `HostReply` TLV v1 for the paused request. Returns `100` (`STEP_NEED_HOST`) or final `STATUS_*`.
- `vb_wasm_session_cancel(session: u64) -> u32` — requests cooperative cancellation (`VB5004`). Returns `1` or `0`.
- `vb_wasm_session_close_hosted(session: u64) -> u32` — drains all remaining live handles into a TLV `0x11` (`Closed`) payload in `out` and frees the session. Returns `1` or `0`.

## Binary TLV v1 Wire Specification

### Hard bounds
- `TLV_VERSION = 1`
- `TLV_MAX_DEPTH = 16` (maximum nested `Array` / `Array2D` depth)
- `TLV_MAX_ARRAY_LEN = 65536` (maximum elements per `Array` or `Array2D`; oversized values are rejected with `VB4003`, never silently truncated)
- `TLV_MAX_TOTAL_NODES = 131072` (maximum total `HostValue` nodes in one message)
- `TLV_MAX_ARGS = 64` (maximum arguments in `EventArgsInput`)
- `TLV_MAX_STRING_BYTES = 33554432` (32 MiB, also capped by session `string_bytes` limit)
- Trailing bytes after any message are rejected.
- `Bool` payload byte must be `0x00` or `0x01`; any other byte is rejected.
- All `String` payloads are validated as strict UTF-8 (embedded `NUL` `0x00` bytes are allowed).
- Every `Obj(Handle)` returned in a `HostReply` or `EventArgsInput` must carry `handle.session_id == session_id`; foreign-session handles are rejected (`VB4002`), and any valid same-session handles decoded earlier in the same buffer are returned in `freed` so nothing leaks.

### Primitives
- `Handle` (16 bytes): `session_id: u64 LE` | `object_id: u32 LE` | `generation: u32 LE`
- `FsHandle` (8 bytes): `id: u32 LE` | `generation: u32 LE`
- `String`: `len: u32 LE` | `utf8_bytes[len]`
- `Bytes`: `len: u32 LE` | `raw_bytes[len]`
- `FreedList`: `count: u32 LE` | `Handle[count]`
- `FsFreedList`: `count: u32 LE` | `FsHandle[count]`
- `FsFlags` (`u8` bitmask): `0x01 = is_dir`, `0x02 = read_only`, `0x04 = hidden`, `0x08 = system`, `0x10 = archive`
- `FsOpenMode` (`u8`): `0x00 = Read`, `0x01 = WriteTruncate`, `0x02 = WriteAppend`, `0x03 = ReadWrite`, `0x04 = ReadWriteCreate`
- `InvokeKind` (1 byte): `0x00 = Method`, `0x01 = PropertyGet`, `0x02 = PropertyLet`, `0x03 = PropertySet`

### `HostValue` (`tag: u8` + payload)
| Tag | Variant | Payload |
|---:|---|---|
| `0x00` | `Empty` | none |
| `0x01` | `Null` | none |
| `0x02` | `Bool` | `u8` (`0` = false, `1` = true) |
| `0x03` | `Byte` | `u8` |
| `0x04` | `Integer` | `i16 LE` |
| `0x05` | `Long` | `i32 LE` |
| `0x06` | `Currency` | `i64 LE` (scaled by 10,000) |
| `0x07` | `Date` | `f64 LE` (IEEE-754 bits, COM serial date) |
| `0x08` | `Double` | `f64 LE` (IEEE-754 bits) |
| `0x09` | `Str` | `String` |
| `0x0A` | `Obj` | `Handle` (16 bytes) |
| `0x0B` | `Array` | `count: u32 LE` \| `HostValue[count]` |
| `0x0C` | `Nothing` | none |
| `0x0D` | `Missing` | none |
| `0x0E` | `Array2D` | `rows: u32 LE` \| `cols: u32 LE` \| `lower_row: i32 LE` \| `lower_col: i32 LE` \| `HostValue[rows * cols]` (row-major; `rows > 0`, `cols > 0`, `rows * cols <= 65536`, upper bounds fit VBA `Long`) |
| `0x0F` | `Error` | `code: i32 LE` (VBA `CVErr` / Excel cell error value, e.g. `2042` for `#N/A`) |
| `0x10` | `Single` | `f32 LE` (IEEE-754 32-bit float, VBA `VarType` 4, e.g. Word `Font.Size`) |

### `HostError` (`tag: u8` + payload)
| Tag | Variant | Payload | Reaches `On Error`? |
|---:|---|---|---|
| `0x01` | `Denied` | `String` message | No (`VB4001`) |
| `0x02` | `StaleHandle` | none | No (`VB4002`) |
| `0x03` | `UnknownRoot` | `String` name | No (`VB4001`) |
| `0x04` | `UnknownMember` | `String` name | No (`VB4001`) |
| `0x05` | `InvalidArgs` | `String` message | No (`VB4003`) |
| `0x06` | `VbaError` | `number: i32 LE` \| `String` message | **Yes** |

### Messages emitted by Visual Blood (`out` buffer)

All messages begin with `version: u8 = 1` | `kind: u8`:

- **`0x01` `GetRoot`** (status `100`):
  `0x01 | 0x01 | FreedList | String(name)`
- **`0x02` `Invoke`** (status `100`):
  `0x01 | 0x02 | FreedList | Handle(receiver) | String(member) | InvokeKind | arg_count: u32 LE | HostValue[arg_count]`
- **`0x03` `InvokeNamed`** (status `100`):
  `0x01 | 0x03 | FreedList | Handle(receiver) | String(member) | InvokeKind | pos_count: u32 LE | HostValue[pos_count] | named_count: u32 LE | (String(name) | HostValue)[named_count]`
- **`0x04` `FileRequest`** (status `100`, only when `capabilities.filesystem == true`):
  `0x01 | 0x04 | FreedList | FsFreedList | file_op: u8 | payload...`
  - `0x01 Open`: `String(path) | FsOpenMode`
  - `0x02 Close`: `FsHandle`
  - `0x03 ReadAt`: `FsHandle | offset: u64 LE | len: u64 LE`
  - `0x04 WriteAt`: `FsHandle | offset: u64 LE | Bytes`
  - `0x05 SetLength`: `FsHandle | len: u64 LE`
  - `0x06 Metadata`: `String(path)`
  - `0x07 List`: `String(dir_path)`
  - `0x08 CreateFolder`: `String(path)`
  - `0x09 RemoveFolder`: `String(path)`
  - `0x0A RemoveFile`: `String(path)`
  - `0x0B Rename`: `String(old_path) | String(new_path)`
  - `0x0C SetAttributes`: `String(path) | attrs: i32 LE`
- **`0x05` `EventDone`** (status `100`, after a mid-run `RaiseEvent` completes while the outer host request stays open):
  `0x01 | 0x05 | FreedList | FsFreedList | handlers_run: u32 LE | arg_count: u32 LE | HostValue[arg_count]`
- **`0x10` `Finished`** (status `!= 100`):
  `0x01 | 0x10 | ended: u8 | has_value: u8 | value_type: i32 LE | error_line: u32 LE | vba_error_number: i32 LE | String(output) | String(value_text) | String(error_code) | FreedList | updated_arg_count: u32 LE | HostValue[updated_arg_count] | FsFreedList`
- **`0x11` `Closed`** (from `vb_wasm_session_close_hosted`):
  `0x01 | 0x11 | FreedList | FsFreedList`

### Messages sent by the host (input buffers)

- **`StepInput`** (passed to `vb_wasm_session_step`):
  - `0x00` `ReplyOk`: `0x01 | 0x00 | HostValue` (valid when paused on `GetRoot`, `Invoke`, `InvokeNamed`, or `EventDone`)
  - `0x01` `ReplyErr`: `0x01 | 0x01 | HostError` (valid when paused on `GetRoot`, `Invoke`, `InvokeNamed`, or `EventDone`)
  - `0x02` `RaiseEvent`: `0x01 | 0x02 | Handle(source) | String(event_name) | arg_count: u32 LE | HostValue[arg_count]` (valid when paused on `Invoke`, `InvokeNamed`, or `EventDone`; runs matching handlers on top of the paused macro and returns `0x05 EventDone` while keeping the outer host request open)
  - `0x03` `FileReply`: `0x01 | 0x03 | tag: u8 | payload...` (valid ONLY when paused on `0x04 FileRequest`):
    - `0x00 Unit`
    - `0x01 Handle`: `FsHandle`
    - `0x02 Bytes`: `Bytes`
    - `0x03 Meta`: `size: u64 LE | FsFlags | mtime_serial: f64 LE`
    - `0x04 Entries`: `count: u32 LE | (String(name) | FsFlags)[count]`
    - `0x05 Err`: `err_tag: u8` (`0x01 NotFound`, `0x02 PathNotFound`, `0x03 PermissionDenied`, `0x04 AlreadyExists`, `0x05 IsDirectory`, `0x06 NotEmpty`, `0x07 InvalidPath`, `0x08 IoError(String)`, `0x09 Denied(String)`)
- **`EventArgsInput`** (passed to `vb_wasm_session_begin_event`):
  - `0x01 | count: u32 LE | HostValue[count]` (or empty 0-byte buffer for 0 args)

## Mid-run `RaiseEvent` / `EventDone` semantics

- **Unhandled VBA errors in a handler:** Event handler frames set `stops_errors = true` (matching Microsoft Excel/Word). If a handler catches its own error (`On Error`), execution completes normally and the host receives `0x05 EventDone`. If an error goes unhandled inside a mid-run handler, it does **not** produce `0x05 EventDone` and does **not** unwind into the outer macro's `On Error` handler; instead the active run aborts cleanly, closes all paused event cells, and returns **`0x10 Finished`** with `status = 4` (`STATUS_VBA_ERROR`), `ended = 0` (the session stays usable for later calls), exact `vba_error_number` / `error_code` / `error_line`, and all live call handles in `FreedList`.
- **Shared limits and nesting depth:** A mid-run `RaiseEvent` handler runs on top of the paused macro and shares the outer run's active `instructions`, `output_bytes`, `string_bytes`, `max_host_requests`, `max_file_requests`, and `call_frames` budgets (unlike top-level idle `vb_wasm_session_begin_event`, which resets per-invocation `instructions`, `output_bytes`, `max_host_requests`, and `max_file_requests`). Maximum `RaiseEvent` nesting depth is bounded by `limits.call_frames` (default `256`, minus currently active VBA frames — each nested `RaiseEvent` pushes at least one handler frame and stops with `VB5001` if exceeded).
- **Malformed/rejected inbound handle rollback:** When an inbound TLV frame fails validation or is rejected (such as `RaiseEvent` during `GetRoot`, or a mismatched `FileReply`), only handles that are NOT already live in the session are placed in `freed`; live handles stay owned by the VM until the session terminates or releases them once.
- **Refused `RaiseEvent` handle release:** If `RaiseEvent` is refused (invalid state such as paused on `FileRequest` or `AttachDocs`, malformed TLV, foreign `session_id`, missing required handler parameters `Err 449`, or a resource limit `VB5001`/`VB5003`), every same-session `Obj` handle carried in `RaiseEvent.args` is rolled back and included (deduplicated) in `Finished.freed` so the host's `HashSet<HostHandle>` leaks zero handles. When `RaiseEvent` has zero matching listeners, `0x05 EventDone` is returned immediately with `handlers_run = 0` and the original `args` echoed back (the VM never takes ownership of any handles in `args`).

## Handle lifecycle invariant

Track live handles in a `HashSet<HostHandle>` (not a raw refcount) because the VM deduplicates identical `(session_id, object_id, generation)` handles and frees each once when the last VBA reference drops.
Every `STEP_NEED_HOST` request (`0x01`/`0x02`/`0x03`), every `Finished` result (`0x10`), and `vb_wasm_session_close_hosted` (`0x11`) carries a `FreedList`. Removing every handle in `freed` across steps and on close guarantees zero leaked handles across normal returns, VBA errors, cancellations, policy stops, and premature closes.

## Golden test vectors

`bindings/wasm/tlv_vectors.json` ships byte-exact hex test vectors covering `HostReply` (all `HostValue` variants + `HostError` variants), `EventArgsInput`, `GetRoot`, `Invoke`, `InvokeNamed`, `Finished`, and `Closed`. Both `bindings/wasm/test_wasm.mjs` and external Rust `wasmi`/`wasmtime` adapters can assert exact byte equality against these vectors.
