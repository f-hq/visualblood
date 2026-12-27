# Visual Blood Stage 2 Plan: File I/O Ground Truth, WASM TLV Stage 2, and Corpus Hillclimbing

## TL;DR

We are extending `visualblood.wasm` (zero WASM imports, alpha mode) with two capabilities that already work inside the Blood engine: opt-in sandboxed File I/O (`0x04 FileRequest` / `0x03 FileReply`) and mid-run host events (`0x02 RaiseEvent` / `0x05 EventDone`), while verifying File I/O byte-for-byte against Microsoft Excel 7.1 first and continuing to grow our Word/Excel macro corpus.

## Track 1 — Windows Excel 7.1 File I/O Ground-Truth Capture

Before exposing File I/O to F-Office or other hosts, verify our VBA file-statement semantics against 64-bit Microsoft Excel `16.0.20729.20116` (`VBE7 7.01.1164`, `en-SG`) with 2 byte-identical runs inside a dedicated remote temp directory (leaving the Word render service untouched and cleaning all temp files on exit).

Cases to capture and replay in memory (`MemoryFileSystem`, `caps: []`, zero disk access in CI):
1. `Print #` spacing (numbers with leading/trailing spaces, strings, booleans, `;` suppression, `,` 14-column print zones, `Spc(n)`, `Tab(n)`, trailing CRLF).
2. `Write #` formatting (quoted strings with embedded quotes, numbers without spaces, `#TRUE#`/`#FALSE#`, `#NULL#`, `#YYYY-MM-DD#`, empty values).
3. `Input #` round-trip of `Write #` output, unquoted numbers/booleans/dates/strings, EOF boundary, and numeric overflow.
4. `Line Input #` across CRLF, LF, trailing line without newline, empty lines, and EOF.
5. `Input(n, #f)` / `Input$(n, #f)` and `InputB` / `InputB$` byte counts.
6. `Open ... For Append` preserving prior bytes and appending at end.
7. `Open ... For Binary` `Put` / `Get` with scalars, fixed/variable strings, packed UDTs, `Seek` (1-based), `LOF`, `Loc`, and `EOF`.
8. `Open ... For Random Len = N` record positioning, `Get`/`Put` by record number, `Loc`, `LOF`, and over-length record Error 59.
9. `Open ... Access Read` write refusal (Error 75), `FreeFile(0)` / `FreeFile(1)`, multi-file `Close #1, #2`, bare `Close`, `Reset`, and `FileAttr`.
10. Directory & file management: `MkDir`, `RmDir`, `ChDir`, `CurDir`, `Dir` with wildcards (`*`, `?`) and `vbDirectory`, `FileLen`, `GetAttr`/`SetAttr`, `FileCopy`, `Name ... As ...`, `Kill`.

Deliverables:
- Observation JSON in `tests/host/observations/fileio-win64-excel-en-SG.json` (plus `tests/host/fileio/FileIoScenarios.bas`).
- Replay test in `pkg/host/file_io_excel_tests.blood` running on `MemoryFileSystem` inside `make check`, fixing every diff against Excel 7.1 to `0` differences.

## Track 2 — WASM TLV v1 Stage 2 (`FileRequest` + Mid-Run `EventDone`)

Keep the **single zero-import stepped coroutine ABI** (`WebAssembly.Module.imports == []`, `vb_wasm_version = 6` in alpha mode) and extend Binary TLV v1 with 4 message kinds + `fs_freed`:

### Config opt-in (`config_json`)
```json
{
  "typelibs": 1,
  "session_id": "1",
  "roots": ["ActiveDocument", "ThisDocument", "Application"],
  "capabilities": {
    "filesystem": true
  }
}
```
- `capabilities.filesystem` defaults to `false`.
- When `false`, every `FileCall` stops with uncatchable `VB4001` and `0x04 FileRequest` is never emitted.

### Wire format additions (TLV v1)
- **Outbound (`out` buffer, WASM -> Host):**
  - `0x04 FileRequest` (status `100`):
    `0x01 | 0x04 | FreedList | FsFreedList | file_op: u8 | payload...`
    12 stateless ops: `0x01 Open`, `0x02 Close`, `0x03 ReadAt`, `0x04 WriteAt`, `0x05 Truncate`, `0x06 Stat`, `0x07 List`, `0x08 MkDir`, `0x09 RmDir`, `0x0A Remove`, `0x0B Rename`, `0x0C SetAttrs`.
  - `0x05 EventDone` (status `100`):
    `0x01 | 0x05 | FreedList | FsFreedList | handlers_run: u32 LE | arg_count: u32 LE | HostValue[arg_count]`
    Emitted when mid-run event handlers finish while the outer `Invoke` is still open. Host inspects `args` (e.g., `Cancel = True`), optionally chains another `0x02 RaiseEvent`, and then answers the outer `Invoke` with `0x00 ReplyOk` or `0x01 ReplyErr`.
  - `0x10 Finished` and `0x11 Closed` append `FsFreedList` (`count: u32 LE | u32[count]`) so every terminal exit drains both COM and file handles atomically.
- **Inbound (`reply_tlv` to `vb_wasm_session_step`, Host -> WASM):**
  - `0x00 ReplyOk` / `0x01 ReplyErr`: valid when paused on `GetRoot`/`Invoke`/`InvokeNamed`/`EventDone`.
  - `0x02 RaiseEvent`: `0x01 | 0x02 | Handle(source) | String(event_name) | arg_count: u32 LE | HostValue[arg_count]` — valid when paused on `Invoke`/`InvokeNamed`/`EventDone`.
  - `0x03 FileReply`: `0x01 | 0x03 | tag: u8 | payload...` (`0x00 Unit`, `0x01 Handle(u32)`, `0x02 Bytes`, `0x03 Meta`, `0x04 Entries`, `0x05 Err(fs_err_tag, msg)`) — valid ONLY when paused on `0x04 FileRequest`.

### Deliverables
- `bindings/wasm/{tlv,office,wasm,wasm_tests}.blood`
- `bindings/wasm/{visualblood,test_wasm}.mjs` (sync + async `filesystem` host callbacks + mid-run `onEvent`/`raiseEvent` reply support + end-to-end tests: `DocumentBeforeSave(Cancel = True)` mid-`Save`, chained `Worksheet_Change` -> `Workbook_SheetChange`, sandboxed virtual-FS round-trip, zero handle leaks)
- Golden vectors in `bindings/wasm/tlv_vectors.json` and updated `docs/WASM_HOST_PROTOCOL.md`

## Track 3 — Corpus Expansion & Blind Validation Hillclimbing

Current baseline (`ab812eb`):
- Word (`f-office-docm`): **676/676 (100%)** valid visible, **159/183 (86.9%)** blind validation
- Excel (`f-office-xlsm`): **574/574 (100%)** valid visible, **152/183 (83.1%)** blind validation

Next hillclimb:
- Source a fresh batch of real-world `.docm`/`.xlsm` macro files into `visible` (keeping `validation`/`holdout` strictly untouched), audit any newly surfaced VBA/COM gaps, fix real bugs, and track blind validation gains cleanly above 90%.
