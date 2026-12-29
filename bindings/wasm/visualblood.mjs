// JavaScript wrapper for visualblood.wasm. It works in Node, in a page and in a worker.
//
// `visualblood.wasm` has ZERO WebAssembly host imports (`WebAssembly.Module.imports(mod) === []`).
// Hosted execution (Word/Excel macros) uses the zero-import stepped binary TLV v1 protocol, so a
// caller can drive host callbacks synchronously (`call`/`raiseEvent`) or asynchronously
// (`callAsync`/`raiseEventAsync`, e.g. awaiting dialogs in a Web Worker without SharedArrayBuffer).

/** Status of a check or run. The `vb` program uses the same numbers as exit codes. */
export const STATUS = Object.freeze({
  OK: 0,
  INVALID: 3,
  VBA_ERROR: 4,
  LIMIT: 5,
  UNSUPPORTED: 6,
  INTERNAL: 70,
});

/** Stepped hosted execution return code when the VM pauses for a host request. */
export const STEP_NEED_HOST = 100;

/** TypeLibrary bitmask flags for `inspectOffice`, `openOfficeHosted`, and `openProjectHosted`. */
export const TYPELIB = Object.freeze({
  NONE: 0,
  WORD: 1,
  EXCEL: 2,
});

/** COM `INVOKEKIND` values on host requests. */
export const INVOKE_KIND = Object.freeze({
  METHOD: 0,
  PROPERTY_GET: 1,
  PROPERTY_LET: 2,
  PROPERTY_SET: 3,
});

/** Binary TLV v1 constants matching `docs/WASM_HOST_PROTOCOL.md`. */
export const TLV = Object.freeze({
  VERSION: 1,
  MAX_DEPTH: 16,
  MAX_ARRAY_LEN: 65536,
  MAX_TOTAL_NODES: 131072,
  MAX_ARGS: 64,
  MSG_GET_ROOT: 0x01,
  MSG_INVOKE: 0x02,
  MSG_INVOKE_NAMED: 0x03,
  MSG_FILE_REQUEST: 0x04,
  MSG_EVENT_DONE: 0x05,
  MSG_FINISHED: 0x10,
  MSG_CLOSED: 0x11,
  VAL_EMPTY: 0x00,
  VAL_NULL: 0x01,
  VAL_BOOL: 0x02,
  VAL_BYTE: 0x03,
  VAL_INT: 0x04,
  VAL_LONG: 0x05,
  VAL_CURRENCY: 0x06,
  VAL_DATE: 0x07,
  VAL_DOUBLE: 0x08,
  VAL_STR: 0x09,
  VAL_OBJ: 0x0a,
  VAL_ARRAY: 0x0b,
  VAL_NOTHING: 0x0c,
  VAL_MISSING: 0x0d,
  VAL_ARRAY_2D: 0x0e,
  VAL_ERROR: 0x0f,
  VAL_SINGLE: 0x10,
  REPLY_OK: 0x00,
  REPLY_ERR: 0x01,
  REPLY_RAISE_EVENT: 0x02,
  REPLY_FILE: 0x03,
  ERR_DENIED: 0x01,
  ERR_STALE_HANDLE: 0x02,
  ERR_UNKNOWN_ROOT: 0x03,
  ERR_UNKNOWN_MEMBER: 0x04,
  ERR_INVALID_ARGS: 0x05,
  ERR_VBA: 0x06,
  FS_OPEN: 0x01,
  FS_CLOSE: 0x02,
  FS_READ_AT: 0x03,
  FS_WRITE_AT: 0x04,
  FS_SET_LENGTH: 0x05,
  FS_METADATA: 0x06,
  FS_LIST: 0x07,
  FS_CREATE_FOLDER: 0x08,
  FS_REMOVE_FOLDER: 0x09,
  FS_REMOVE_FILE: 0x0a,
  FS_RENAME: 0x0b,
  FS_SET_ATTRIBUTES: 0x0c,
  FS_MODE_READ: 0x00,
  FS_MODE_WRITE_TRUNCATE: 0x01,
  FS_MODE_WRITE_APPEND: 0x02,
  FS_MODE_READ_WRITE: 0x03,
  FS_MODE_READ_WRITE_CREATE: 0x04,
  FREPLY_UNIT: 0x00,
  FREPLY_HANDLE: 0x01,
  FREPLY_BYTES: 0x02,
  FREPLY_META: 0x03,
  FREPLY_ENTRIES: 0x04,
  FREPLY_ERR: 0x05,
  FSERR_NOT_FOUND: 0x01,
  FSERR_PATH_NOT_FOUND: 0x02,
  FSERR_PERMISSION_DENIED: 0x03,
  FSERR_ALREADY_EXISTS: 0x04,
  FSERR_IS_DIRECTORY: 0x05,
  FSERR_NOT_EMPTY: 0x06,
  FSERR_INVALID_PATH: 0x07,
  FSERR_IO_ERROR: 0x08,
  FSERR_DENIED: 0x09,
});

const VERSION = 6;
const MAX_INPUT_BYTES = 64 * 1024 * 1024;
const RESERVED_MISSING_ERROR_CODE = -2147352572;
const encoder = new TextEncoder();
const decoder = new TextDecoder("utf-8", { ignoreBOM: true });
const strictDecoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });

function checkBudget(maxInstructions) {
  if (typeof maxInstructions === "bigint") {
    if (maxInstructions < 0n || maxInstructions > 0xffffffffffffffffn) {
      throw new RangeError("maxInstructions must be an unsigned 64-bit integer");
    }
    return maxInstructions;
  }
  if (
    typeof maxInstructions !== "number" ||
    !Number.isInteger(maxInstructions) ||
    maxInstructions < 0 ||
    !Number.isSafeInteger(maxInstructions)
  ) {
    throw new RangeError("maxInstructions must be a non-negative integer");
  }
  return BigInt(maxInstructions);
}

function toU32(value, label) {
  if (typeof value === "bigint") {
    if (value < 0n || value > 0xffffffffn) throw new RangeError(`${label} out of u32 range`);
    return Number(value);
  }
  if (typeof value === "number" && Number.isInteger(value) && value >= 0 && value <= 0xffffffff) {
    return value;
  }
  throw new RangeError(`${label} must be an integer in [0, 4294967295]`);
}

function toI32(value, label) {
  if (typeof value === "bigint") {
    if (value < -0x80000000n || value > 0x7fffffffn) throw new RangeError(`${label} out of i32 range`);
    return Number(value);
  }
  if (typeof value === "number" && Number.isInteger(value) && value >= -2147483648 && value <= 2147483647) {
    return value;
  }
  throw new RangeError(`${label} must be an integer in [-2147483648, 2147483647]`);
}

function toU64BigInt(value, label) {
  if (typeof value === "bigint") {
    if (value < 0n || value > 0xffffffffffffffffn) throw new RangeError(`${label} out of u64 range`);
    return value;
  }
  if (typeof value === "number" && Number.isInteger(value) && value >= 0 && Number.isSafeInteger(value)) {
    return BigInt(value);
  }
  throw new TypeError(`${label} must be a non-negative integer or BigInt`);
}

function toI64BigInt(value, label) {
  if (typeof value === "bigint") {
    if (value < -0x8000000000000000n || value > 0x7fffffffffffffffn) throw new RangeError(`${label} out of i64 range`);
    return value;
  }
  if (typeof value === "number" && Number.isInteger(value) && Number.isSafeInteger(value)) {
    return BigInt(value);
  }
  throw new TypeError(`${label} must be an integer or BigInt`);
}

function toBytes(input) {
  if (typeof input === "string") {
    if (input.length > MAX_INPUT_BYTES) {
      throw new RangeError(`input exceeds maximum size of ${MAX_INPUT_BYTES} bytes`);
    }
    const bytes = encoder.encode(input);
    if (bytes.length > MAX_INPUT_BYTES) {
      throw new RangeError(`input exceeds maximum size of ${MAX_INPUT_BYTES} bytes`);
    }
    return bytes;
  }
  if (input instanceof Uint8Array) {
    if (input.byteLength > MAX_INPUT_BYTES) {
      throw new RangeError(`input exceeds maximum size of ${MAX_INPUT_BYTES} bytes`);
    }
    return input;
  }
  throw new TypeError("input must be a string or Uint8Array");
}

/** Each argument as its length in four bytes, the lowest first, and then its UTF-8 text. */
function packArgs(args) {
  const texts = args.map((arg) => (arg instanceof Uint8Array ? toBytes(arg) : toBytes(String(arg))));
  const total = texts.reduce((size, text) => size + 4 + text.length, 0);
  if (total > MAX_INPUT_BYTES) {
    throw new RangeError(`packed arguments exceed maximum size of ${MAX_INPUT_BYTES} bytes`);
  }
  const packed = new Uint8Array(total);
  const view = new DataView(packed.buffer);
  let at = 0;
  for (const text of texts) {
    view.setUint32(at, text.length, true);
    packed.set(text, at + 4);
    at += 4 + text.length;
  }
  return packed;
}

const STANDARD_MODULE_KINDS = Object.freeze({ standard: 0, class: 1 });
const HOSTED_MODULE_KINDS = Object.freeze({ standard: 0, class: 1, document: 2, form: 3 });

/** Each module as its kind and two lengths in four bytes each, and then its name and its source. */
function packModules(modules, allowOfficeKinds = false) {
  const allowed = allowOfficeKinds ? HOSTED_MODULE_KINDS : STANDARD_MODULE_KINDS;
  const parts = modules.map(({ name = "", kind = "standard", source }) => {
    if (!Object.hasOwn(allowed, kind)) throw new TypeError(`unknown module kind "${kind}"`);
    return { kind: allowed[kind], name: toBytes(name), source: toBytes(source) };
  });
  const total = parts.reduce((size, { name, source }) => size + 12 + name.length + source.length, 0);
  if (total > MAX_INPUT_BYTES) {
    throw new RangeError(`packed modules exceed maximum size of ${MAX_INPUT_BYTES} bytes`);
  }
  const packed = new Uint8Array(total);
  const view = new DataView(packed.buffer);
  let at = 0;
  for (const { kind, name, source } of parts) {
    view.setUint32(at, kind, true);
    view.setUint32(at + 4, name.length, true);
    view.setUint32(at + 8, source.length, true);
    packed.set(name, at + 12);
    packed.set(source, at + 12 + name.length);
    at += 12 + name.length + source.length;
  }
  return packed;
}

// ---- Binary TLV v1 reference codec ----

function checkIntRange(value, min, max, label) {
  if (typeof value !== "number" || !Number.isInteger(value) || value < min || value > max) {
    throw new RangeError(`${label} must be an integer in [${min}, ${max}]`);
  }
  return value;
}

class TlvWriter {
  #buf = new Uint8Array(128);
  #view = new DataView(this.#buf.buffer);
  #len = 0;
  #nodes = 0;

  #ensure(extra) {
    const need = this.#len + extra;
    if (need <= this.#buf.length) return;
    let cap = this.#buf.length;
    while (cap < need) cap *= 2;
    const next = new Uint8Array(cap);
    next.set(this.#buf.subarray(0, this.#len));
    this.#buf = next;
    this.#view = new DataView(this.#buf.buffer);
  }

  u8(v) {
    this.#ensure(1);
    this.#buf[this.#len++] = v & 0xff;
  }

  i16(v) {
    this.#ensure(2);
    this.#view.setInt16(this.#len, v, true);
    this.#len += 2;
  }

  u32(v) {
    this.#ensure(4);
    this.#view.setUint32(this.#len, v >>> 0, true);
    this.#len += 4;
  }

  i32(v) {
    this.#ensure(4);
    this.#view.setInt32(this.#len, v | 0, true);
    this.#len += 4;
  }

  u64(v) {
    this.#ensure(8);
    this.#view.setBigUint64(this.#len, toU64BigInt(v, "u64"), true);
    this.#len += 8;
  }

  i64(v) {
    this.#ensure(8);
    this.#view.setBigInt64(this.#len, toI64BigInt(v, "i64"), true);
    this.#len += 8;
  }

  f32(v) {
    const n = Number(v);
    const f = Math.fround(n);
    if (!Number.isFinite(f)) {
      throw new RangeError(`TLV single value out of finite float32 range: ${v}`);
    }
    this.#ensure(4);
    this.#view.setFloat32(this.#len, f, true);
    this.#len += 4;
  }

  f64(v) {
    const n = Number(v);
    if (!Number.isFinite(n)) {
      throw new RangeError(`TLV double value must be finite: ${v}`);
    }
    this.#ensure(8);
    this.#view.setFloat64(this.#len, n, true);
    this.#len += 8;
  }

  str(s) {
    const bytes = encoder.encode(String(s));
    this.u32(bytes.length);
    this.#ensure(bytes.length);
    this.#buf.set(bytes, this.#len);
    this.#len += bytes.length;
  }

  handle(h) {
    if (!h || typeof h !== "object") throw new TypeError("HostHandle must be an object");
    this.u64(h.sessionId ?? h.session_id ?? 0n);
    this.u32(toU32(h.objectId ?? h.object_id ?? 0, "handle.objectId"));
    this.u32(toU32(h.generation ?? 0, "handle.generation"));
  }

  fsHandle(h) {
    if (!h || typeof h !== "object") throw new TypeError("FsHandle must be an object");
    this.u32(toU32(h.id ?? 0, "fsHandle.id"));
    this.u32(toU32(h.generation ?? 0, "fsHandle.generation"));
  }

  bytes(arr) {
    const u8 = arr instanceof Uint8Array ? arr : new Uint8Array(arr);
    this.u32(u8.length);
    this.#ensure(u8.length);
    this.#buf.set(u8, this.#len);
    this.#len += u8.length;
  }

  value(v, depth = 0) {
    if (depth > TLV.MAX_DEPTH) throw new RangeError(`TLV array nesting exceeds limit of ${TLV.MAX_DEPTH}`);
    if (this.#nodes >= TLV.MAX_TOTAL_NODES) {
      throw new RangeError(`TLV value node count exceeds limit of ${TLV.MAX_TOTAL_NODES}`);
    }
    this.#nodes++;
    if (!v || typeof v !== "object" || typeof v.kind !== "string") {
      throw new TypeError("HostValue must be an object with a string `kind`");
    }
    switch (v.kind) {
      case "empty":
        this.u8(TLV.VAL_EMPTY);
        break;
      case "null":
        this.u8(TLV.VAL_NULL);
        break;
      case "bool":
        this.u8(TLV.VAL_BOOL);
        this.u8(v.value ? 1 : 0);
        break;
      case "byte":
        this.u8(TLV.VAL_BYTE);
        this.u8(checkIntRange(v.value, 0, 255, "byte"));
        break;
      case "integer":
        this.u8(TLV.VAL_INT);
        this.i16(checkIntRange(v.value, -32768, 32767, "integer"));
        break;
      case "long":
        this.u8(TLV.VAL_LONG);
        this.i32(checkIntRange(v.value, -2147483648, 2147483647, "long"));
        break;
      case "currency":
        this.u8(TLV.VAL_CURRENCY);
        this.i64(v.value);
        break;
      case "date":
        this.u8(TLV.VAL_DATE);
        this.f64(v.value);
        break;
      case "single":
        this.u8(TLV.VAL_SINGLE);
        this.f32(v.value);
        break;
      case "double":
        this.u8(TLV.VAL_DOUBLE);
        this.f64(v.value);
        break;
      case "string":
        this.u8(TLV.VAL_STR);
        this.str(v.value);
        break;
      case "object":
        this.u8(TLV.VAL_OBJ);
        this.handle(v.handle);
        break;
      case "array": {
        if (depth >= TLV.MAX_DEPTH) throw new RangeError(`TLV array nesting exceeds limit of ${TLV.MAX_DEPTH}`);
        const items = v.items;
        if (!Array.isArray(items)) throw new TypeError("array HostValue requires `items` array");
        if (items.length > TLV.MAX_ARRAY_LEN) throw new RangeError(`TLV array length ${items.length} exceeds limit`);
        this.u8(TLV.VAL_ARRAY);
        this.u32(items.length);
        for (const item of items) this.value(item, depth + 1);
        break;
      }
      case "nothing":
        this.u8(TLV.VAL_NOTHING);
        break;
      case "missing":
        this.u8(TLV.VAL_MISSING);
        break;
      case "array2d": {
        if (depth >= TLV.MAX_DEPTH) throw new RangeError(`TLV array nesting exceeds limit of ${TLV.MAX_DEPTH}`);
        const rows = checkIntRange(v.rows, 1, TLV.MAX_ARRAY_LEN, "array2d.rows");
        const cols = checkIntRange(v.cols, 1, TLV.MAX_ARRAY_LEN, "array2d.cols");
        const lowerRow = checkIntRange(v.lowerRow ?? v.lower_row ?? 1, -2147483648, 2147483647, "array2d.lowerRow");
        const lowerCol = checkIntRange(v.lowerCol ?? v.lower_col ?? 1, -2147483648, 2147483647, "array2d.lowerCol");
        if (lowerRow + rows - 1 > 2147483647 || lowerCol + cols - 1 > 2147483647) {
          throw new RangeError("TLV 2D array upper bound overflows VBA Long");
        }
        const total = rows * cols;
        if (total > TLV.MAX_ARRAY_LEN) throw new RangeError(`TLV 2D array length ${total} exceeds limit`);
        const items = v.items;
        if (!Array.isArray(items) || items.length !== total) {
          throw new RangeError(`array2d items length must equal rows * cols (${total})`);
        }
        this.u8(TLV.VAL_ARRAY_2D);
        this.u32(rows);
        this.u32(cols);
        this.i32(lowerRow);
        this.i32(lowerCol);
        for (const item of items) this.value(item, depth + 1);
        break;
      }
      case "error": {
        const code = checkIntRange(v.code, -2147483648, 2147483647, "error.code");
        if (code === RESERVED_MISSING_ERROR_CODE) {
          throw new RangeError("error.code -2147352572 is reserved for Missing; use { kind: \"missing\" }");
        }
        this.u8(TLV.VAL_ERROR);
        this.i32(code);
        break;
      }
      default:
        throw new TypeError(`unknown HostValue kind "${v.kind}"`);
    }
  }

  finish() {
    return this.#buf.slice(0, this.#len);
  }
}

class TlvReader {
  #bytes;
  #view;
  #at = 0;
  #nodes = 0;

  constructor(bytes) {
    this.#bytes = bytes;
    this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  get remaining() {
    return this.#bytes.byteLength - this.#at;
  }

  u8() {
    if (this.remaining < 1) throw new RangeError("TLV buffer truncated");
    return this.#bytes[this.#at++];
  }

  i16() {
    if (this.remaining < 2) throw new RangeError("TLV buffer truncated");
    const v = this.#view.getInt16(this.#at, true);
    this.#at += 2;
    return v;
  }

  u32() {
    if (this.remaining < 4) throw new RangeError("TLV buffer truncated");
    const v = this.#view.getUint32(this.#at, true);
    this.#at += 4;
    return v;
  }

  i32() {
    if (this.remaining < 4) throw new RangeError("TLV buffer truncated");
    const v = this.#view.getInt32(this.#at, true);
    this.#at += 4;
    return v;
  }

  u64() {
    if (this.remaining < 8) throw new RangeError("TLV buffer truncated");
    const v = this.#view.getBigUint64(this.#at, true);
    this.#at += 8;
    return v;
  }

  i64() {
    if (this.remaining < 8) throw new RangeError("TLV buffer truncated");
    const v = this.#view.getBigInt64(this.#at, true);
    this.#at += 8;
    return v;
  }

  f32() {
    if (this.remaining < 4) throw new RangeError("TLV buffer truncated");
    const v = this.#view.getFloat32(this.#at, true);
    this.#at += 4;
    return v;
  }

  f64() {
    if (this.remaining < 8) throw new RangeError("TLV buffer truncated");
    const v = this.#view.getFloat64(this.#at, true);
    this.#at += 8;
    return v;
  }

  str() {
    const len = this.u32();
    if (this.remaining < len) throw new RangeError("TLV string truncated");
    const slice = this.#bytes.subarray(this.#at, this.#at + len);
    this.#at += len;
    return strictDecoder.decode(slice);
  }

  handle() {
    return { sessionId: this.u64(), objectId: this.u32(), generation: this.u32() };
  }

  freed() {
    const count = this.u32();
    const out = [];
    for (let i = 0; i < count; i++) out.push(this.handle());
    return out;
  }

  fsHandle() {
    return { id: this.u32(), generation: this.u32() };
  }

  fsFreed() {
    const count = this.u32();
    const out = [];
    for (let i = 0; i < count; i++) out.push(this.fsHandle());
    return out;
  }

  bytes() {
    const len = this.u32();
    if (this.remaining < len) throw new RangeError("TLV byte slice truncated");
    const slice = this.#bytes.slice(this.#at, this.#at + len);
    this.#at += len;
    return slice;
  }

  value(depth = 0) {
    if (depth > TLV.MAX_DEPTH) throw new RangeError(`TLV array nesting exceeds limit of ${TLV.MAX_DEPTH}`);
    if (this.#nodes >= TLV.MAX_TOTAL_NODES) {
      throw new RangeError(`TLV value node count exceeds limit of ${TLV.MAX_TOTAL_NODES}`);
    }
    this.#nodes++;
    const tag = this.u8();
    switch (tag) {
      case TLV.VAL_EMPTY:
        return { kind: "empty" };
      case TLV.VAL_NULL:
        return { kind: "null" };
      case TLV.VAL_BOOL: {
        const b = this.u8();
        if (b !== 0 && b !== 1) throw new RangeError("TLV bool byte must be 0 or 1");
        return { kind: "bool", value: b === 1 };
      }
      case TLV.VAL_BYTE:
        return { kind: "byte", value: this.u8() };
      case TLV.VAL_INT:
        return { kind: "integer", value: this.i16() };
      case TLV.VAL_LONG:
        return { kind: "long", value: this.i32() };
      case TLV.VAL_CURRENCY:
        return { kind: "currency", value: this.i64() };
      case TLV.VAL_DATE:
        return { kind: "date", value: this.f64() };
      case TLV.VAL_DOUBLE: {
        const val = this.f64();
        if (!Number.isFinite(val)) throw new RangeError("TLV double value must be finite");
        return { kind: "double", value: val };
      }
      case TLV.VAL_STR:
        return { kind: "string", value: this.str() };
      case TLV.VAL_OBJ:
        return { kind: "object", handle: this.handle() };
      case TLV.VAL_ARRAY: {
        if (depth >= TLV.MAX_DEPTH) throw new RangeError(`TLV array nesting exceeds limit of ${TLV.MAX_DEPTH}`);
        const count = this.u32();
        if (count > TLV.MAX_ARRAY_LEN) throw new RangeError(`TLV array length ${count} exceeds limit`);
        const items = [];
        for (let i = 0; i < count; i++) items.push(this.value(depth + 1));
        return { kind: "array", items };
      }
      case TLV.VAL_NOTHING:
        return { kind: "nothing" };
      case TLV.VAL_MISSING:
        return { kind: "missing" };
      case TLV.VAL_ARRAY_2D: {
        if (depth >= TLV.MAX_DEPTH) throw new RangeError(`TLV array nesting exceeds limit of ${TLV.MAX_DEPTH}`);
        const rows = this.u32();
        const cols = this.u32();
        const lowerRow = this.i32();
        const lowerCol = this.i32();
        if (rows === 0 || cols === 0) throw new RangeError("TLV 2D array dimensions must be positive");
        if (lowerRow + rows - 1 > 2147483647 || lowerCol + cols - 1 > 2147483647) {
          throw new RangeError("TLV 2D array upper bound overflows VBA Long");
        }
        const total = rows * cols;
        if (total > TLV.MAX_ARRAY_LEN) throw new RangeError(`TLV 2D array length ${total} exceeds limit`);
        const items = [];
        for (let i = 0; i < total; i++) items.push(this.value(depth + 1));
        return { kind: "array2d", rows, cols, lowerRow, lowerCol, items };
      }
      case TLV.VAL_ERROR:
        return { kind: "error", code: this.i32() };
      case TLV.VAL_SINGLE: {
        const val = this.f32();
        if (!Number.isFinite(val)) throw new RangeError("TLV single value must be finite");
        return { kind: "single", value: val };
      }
      default:
        throw new RangeError(`unknown TLV HostValue tag ${tag}`);
    }
  }

  assertDone() {
    if (this.remaining !== 0) throw new RangeError(`TLV buffer has ${this.remaining} trailing bytes`);
  }
}

/** Encodes a `HostReply` (`{ ok: HostValue }` or `{ err: HostError }`) into TLV v1 bytes. */
export function encodeHostReply(reply) {
  const w = new TlvWriter();
  w.u8(TLV.VERSION);
  if (Object.hasOwn(reply, "ok")) {
    w.u8(TLV.REPLY_OK);
    w.value(reply.ok, 0);
  } else if (Object.hasOwn(reply, "err")) {
    const err = reply.err;
    w.u8(TLV.REPLY_ERR);
    switch (err.kind) {
      case "denied":
        w.u8(TLV.ERR_DENIED);
        w.str(err.message ?? "");
        break;
      case "stale_handle":
        w.u8(TLV.ERR_STALE_HANDLE);
        break;
      case "unknown_root":
        w.u8(TLV.ERR_UNKNOWN_ROOT);
        w.str(err.name ?? "");
        break;
      case "unknown_member":
        w.u8(TLV.ERR_UNKNOWN_MEMBER);
        w.str(err.name ?? "");
        break;
      case "invalid_args":
        w.u8(TLV.ERR_INVALID_ARGS);
        w.str(err.message ?? "");
        break;
      case "vba":
        w.u8(TLV.ERR_VBA);
        w.i32(toI32(err.number ?? 0, "err.number"));
        w.str(err.message ?? "");
        break;
      default:
        throw new TypeError(`unknown HostError kind "${err.kind}"`);
    }
  } else {
    throw new TypeError("HostReply must have either `ok` or `err`");
  }
  return w.finish();
}

/** Encodes an array of `HostValue` event arguments into TLV v1 bytes. */
export function encodeEventArgs(args = []) {
  if (args.length > TLV.MAX_ARGS) throw new RangeError(`event argument count ${args.length} exceeds limit`);
  const w = new TlvWriter();
  w.u8(TLV.VERSION);
  w.u32(args.length);
  for (const arg of args) w.value(arg, 0);
  return w.finish();
}

/** Encodes an inbound `RaiseEvent` (`0x02`) reply for `vb_wasm_session_step`. */
export function encodeRaiseEvent(source, eventName, args = []) {
  if (args.length > TLV.MAX_ARGS) throw new RangeError(`event argument count ${args.length} exceeds limit`);
  const w = new TlvWriter();
  w.u8(TLV.VERSION);
  w.u8(TLV.REPLY_RAISE_EVENT);
  w.handle(source);
  w.str(eventName);
  w.u32(args.length);
  for (const arg of args) w.value(arg, 0);
  return w.finish();
}

function encodeFsFlags(obj) {
  return (
    (obj.isDir || obj.is_dir ? 0x01 : 0) |
    (obj.readOnly || obj.read_only ? 0x02 : 0) |
    (obj.hidden ? 0x04 : 0) |
    (obj.system ? 0x08 : 0) |
    (obj.archive ? 0x10 : 0)
  );
}

/** Encodes an inbound `FileReply` (`0x03`) for `vb_wasm_session_step`. */
export function encodeFileReply(reply) {
  const w = new TlvWriter();
  w.u8(TLV.VERSION);
  w.u8(TLV.REPLY_FILE);
  if (!reply || typeof reply !== "object" || typeof reply.kind !== "string") {
    throw new TypeError("FileReply must be an object with a string `kind`");
  }
  switch (reply.kind) {
    case "unit":
      w.u8(TLV.FREPLY_UNIT);
      break;
    case "handle":
      w.u8(TLV.FREPLY_HANDLE);
      w.fsHandle(reply.handle);
      break;
    case "bytes":
      w.u8(TLV.FREPLY_BYTES);
      w.bytes(reply.data);
      break;
    case "meta":
      w.u8(TLV.FREPLY_META);
      w.u64(reply.size ?? 0n);
      w.u8(encodeFsFlags(reply));
      w.f64(reply.mtimeSerial ?? reply.mtime_serial ?? 0);
      break;
    case "entries": {
      const entries = reply.entries;
      if (!Array.isArray(entries)) throw new TypeError("entries FileReply requires `entries` array");
      if (entries.length > TLV.MAX_ARRAY_LEN) throw new RangeError("TLV entries count exceeds limit");
      w.u8(TLV.FREPLY_ENTRIES);
      w.u32(entries.length);
      for (const e of entries) {
        w.str(e.name);
        w.u8(encodeFsFlags(e));
      }
      break;
    }
    case "err": {
      w.u8(TLV.FREPLY_ERR);
      switch (reply.error) {
        case "not_found": w.u8(TLV.FSERR_NOT_FOUND); break;
        case "path_not_found": w.u8(TLV.FSERR_PATH_NOT_FOUND); break;
        case "permission_denied": w.u8(TLV.FSERR_PERMISSION_DENIED); break;
        case "already_exists": w.u8(TLV.FSERR_ALREADY_EXISTS); break;
        case "is_directory": w.u8(TLV.FSERR_IS_DIRECTORY); break;
        case "not_empty": w.u8(TLV.FSERR_NOT_EMPTY); break;
        case "invalid_path": w.u8(TLV.FSERR_INVALID_PATH); break;
        case "io_error":
          w.u8(TLV.FSERR_IO_ERROR);
          w.str(reply.message ?? "");
          break;
        case "denied":
          w.u8(TLV.FSERR_DENIED);
          w.str(reply.message ?? "");
          break;
        default:
          throw new TypeError(`unknown FsError "${reply.error}"`);
      }
      break;
    }
    default:
      throw new TypeError(`unknown FileReply kind "${reply.kind}"`);
  }
  return w.finish();
}

const FS_MODE_NAMES = Object.freeze(["read", "write_truncate", "write_append", "read_write", "read_write_create"]);

function decodeFileRequest(r, freed, fsFreed) {
  const op = r.u8();
  switch (op) {
    case TLV.FS_OPEN: {
      const path = r.str();
      const modeCode = r.u8();
      const mode = FS_MODE_NAMES[modeCode];
      if (!mode) throw new RangeError(`unknown FsOpenMode ${modeCode}`);
      return { kind: "file_request", freed, fsFreed, op: "open", path, mode };
    }
    case TLV.FS_CLOSE:
      return { kind: "file_request", freed, fsFreed, op: "close", handle: r.fsHandle() };
    case TLV.FS_READ_AT:
      return { kind: "file_request", freed, fsFreed, op: "read_at", handle: r.fsHandle(), offset: r.u64(), len: r.u64() };
    case TLV.FS_WRITE_AT:
      return { kind: "file_request", freed, fsFreed, op: "write_at", handle: r.fsHandle(), offset: r.u64(), data: r.bytes() };
    case TLV.FS_SET_LENGTH:
      return { kind: "file_request", freed, fsFreed, op: "set_length", handle: r.fsHandle(), len: r.u64() };
    case TLV.FS_METADATA:
      return { kind: "file_request", freed, fsFreed, op: "metadata", path: r.str() };
    case TLV.FS_LIST:
      return { kind: "file_request", freed, fsFreed, op: "list", dirPath: r.str() };
    case TLV.FS_CREATE_FOLDER:
      return { kind: "file_request", freed, fsFreed, op: "create_folder", path: r.str() };
    case TLV.FS_REMOVE_FOLDER:
      return { kind: "file_request", freed, fsFreed, op: "remove_folder", path: r.str() };
    case TLV.FS_REMOVE_FILE:
      return { kind: "file_request", freed, fsFreed, op: "remove_file", path: r.str() };
    case TLV.FS_RENAME:
      return { kind: "file_request", freed, fsFreed, op: "rename", oldPath: r.str(), newPath: r.str() };
    case TLV.FS_SET_ATTRIBUTES:
      return { kind: "file_request", freed, fsFreed, op: "set_attributes", path: r.str(), attrs: r.i32() };
    default:
      throw new RangeError(`unknown TLV FileRequest op ${op}`);
  }
}

/** Decodes a step payload (`GetRoot`, `Invoke`, `InvokeNamed`, `FileRequest`, `EventDone`, `Finished`, or `Closed`) from TLV v1 bytes. */
export function decodeStepMessage(bytes) {
  const r = new TlvReader(bytes);
  const version = r.u8();
  if (version !== TLV.VERSION) throw new RangeError(`unsupported TLV version ${version}`);
  const kind = r.u8();
  let msg;
  switch (kind) {
    case TLV.MSG_GET_ROOT:
      msg = { kind: "get_root", freed: r.freed(), name: r.str() };
      break;
    case TLV.MSG_INVOKE: {
      const freed = r.freed();
      const receiver = r.handle();
      const member = r.str();
      const invokeKind = r.u8();
      const count = r.u32();
      const args = [];
      for (let i = 0; i < count; i++) args.push(r.value(0));
      msg = { kind: "invoke", freed, receiver, member, invokeKind, args };
      break;
    }
    case TLV.MSG_INVOKE_NAMED: {
      const freed = r.freed();
      const receiver = r.handle();
      const member = r.str();
      const invokeKind = r.u8();
      const posCount = r.u32();
      const positional = [];
      for (let i = 0; i < posCount; i++) positional.push(r.value(0));
      const namedCount = r.u32();
      const named = [];
      for (let i = 0; i < namedCount; i++) named.push({ name: r.str(), value: r.value(0) });
      msg = { kind: "invoke_named", freed, receiver, member, invokeKind, positional, named };
      break;
    }
    case TLV.MSG_FILE_REQUEST: {
      const freed = r.freed();
      const fsFreed = r.fsFreed();
      msg = decodeFileRequest(r, freed, fsFreed);
      break;
    }
    case TLV.MSG_EVENT_DONE: {
      const freed = r.freed();
      const fsFreed = r.fsFreed();
      const handlersRun = r.u32();
      const argCount = r.u32();
      const args = [];
      for (let i = 0; i < argCount; i++) args.push(r.value(0));
      msg = { kind: "event_done", freed, fsFreed, handlersRun, args };
      break;
    }
    case TLV.MSG_FINISHED: {
      const ended = r.u8() !== 0;
      const hasValue = r.u8() !== 0;
      const valueType = r.i32();
      const errorLine = r.u32();
      const vbaErrorNumber = r.i32();
      const output = r.str();
      const valueText = r.str();
      const errorCode = r.str();
      const freed = r.freed();
      const argCount = r.u32();
      const args = [];
      for (let i = 0; i < argCount; i++) args.push(r.value(0));
      const fsFreed = r.fsFreed();
      msg = {
        kind: "finished",
        ended,
        value: hasValue ? { varType: valueType, text: valueText } : null,
        errorLine: errorLine === 0 ? null : errorLine,
        vbaErrorNumber: vbaErrorNumber === 0 ? null : vbaErrorNumber,
        output,
        errorCode: errorCode.length === 0 ? null : errorCode,
        freed,
        fsFreed,
        args,
      };
      break;
    }
    case TLV.MSG_CLOSED:
      msg = { kind: "closed", freed: r.freed(), fsFreed: r.fsFreed() };
      break;
    default:
      throw new RangeError(`unknown TLV message kind ${kind}`);
  }
  r.assertDone();
  return msg;
}

function serializeConfig(config) {
  const out = {};
  if (config.typelibs !== undefined) out.typelibs = toU32(config.typelibs, "typelibs");
  if (config.sessionId !== undefined) out.session_id = String(toU64BigInt(config.sessionId, "sessionId"));
  if (config.roots !== undefined) out.roots = [...config.roots];
  if (config.docHandles !== undefined) {
    out.doc_handles = {};
    for (const [root, h] of Object.entries(config.docHandles)) {
      if (!h || typeof h !== "object") throw new TypeError(`docHandles["${root}"] must be an object`);
      out.doc_handles[root] = {
        session_id: String(toU64BigInt(h.sessionId ?? h.session_id ?? config.sessionId ?? 0n, "docHandle.sessionId")),
        object_id: toU32(h.objectId ?? h.object_id ?? 0, "docHandle.objectId"),
        generation: toU32(h.generation ?? 0, "docHandle.generation"),
      };
    }
  }
  if (config.limits !== undefined) {
    const l = config.limits;
    out.limits = {};
    if (l.sourceBytes !== undefined) out.limits.source_bytes = String(toU64BigInt(l.sourceBytes, "limits.sourceBytes"));
    if (l.instructions !== undefined) out.limits.instructions = String(toU64BigInt(l.instructions, "limits.instructions"));
    if (l.outputBytes !== undefined) out.limits.output_bytes = String(toU64BigInt(l.outputBytes, "limits.outputBytes"));
    if (l.stringBytes !== undefined) out.limits.string_bytes = String(toU64BigInt(l.stringBytes, "limits.stringBytes"));
    if (l.callFrames !== undefined) out.limits.call_frames = String(toU32(l.callFrames, "limits.callFrames"));
    if (l.maxHostRequests !== undefined) out.limits.max_host_requests = String(toU64BigInt(l.maxHostRequests, "limits.maxHostRequests"));
    if (l.maxFileRequests !== undefined) out.limits.max_file_requests = String(toU64BigInt(l.maxFileRequests, "limits.maxFileRequests"));
  }
  if (config.capabilities !== undefined) {
    if (config.capabilities === null || typeof config.capabilities !== "object") {
      throw new TypeError("capabilities must be an object");
    }
    const fsCap = config.capabilities.filesystem;
    if (fsCap !== undefined && typeof fsCap !== "boolean") {
      throw new TypeError("capabilities.filesystem must be a boolean");
    }
    out.capabilities = { filesystem: fsCap === true };
  }
  if (config.onDemandBodies !== undefined) {
    if (typeof config.onDemandBodies !== "boolean") {
      throw new TypeError("onDemandBodies must be a boolean");
    }
    out.on_demand_bodies = config.onDemandBodies;
  }
  return JSON.stringify(out);
}

function releaseAll(host, handles, fsHandles) {
  let firstErr = null;
  if (host?.releaseHandle && handles?.length) {
    for (const h of handles) {
      try {
        host.releaseHandle(h);
      } catch (err) {
        if (firstErr === null) firstErr = err;
      }
    }
  }
  if (host?.filesystem?.close && fsHandles?.length) {
    for (const fh of fsHandles) {
      try {
        host.filesystem.close(fh);
      } catch (err) {
        if (firstErr === null) firstErr = err;
      }
    }
  } else if (host?.releaseFsHandle && fsHandles?.length) {
    for (const fh of fsHandles) {
      try {
        host.releaseFsHandle(fh);
      } catch (err) {
        if (firstErr === null) firstErr = err;
      }
    }
  }
  if (firstErr !== null) throw firstErr;
}

function normalizeStepReply(res) {
  if (res && typeof res === "object") {
    if (Object.hasOwn(res, "ok") || Object.hasOwn(res, "err") || Object.hasOwn(res, "raise")) return res;
  }
  return { ok: res };
}

function dispatchHostSync(host, msg) {
  try {
    if (msg.kind === "file_request") {
      if (!host.filesystem || typeof host.filesystem.handle !== "function") {
        return { file: { kind: "err", error: "denied", message: "filesystem capability not implemented by host" } };
      }
      return { file: host.filesystem.handle(msg) };
    }
    if (msg.kind === "event_done") {
      if (typeof host.onEventDone !== "function") {
        return { err: { kind: "invalid_args", message: "host raised an event without implementing onEventDone" } };
      }
      return normalizeStepReply(host.onEventDone(msg));
    }
    if (msg.kind === "get_root") {
      const res = host.getRoot(msg.name);
      return res && typeof res === "object" && Object.hasOwn(res, "err")
        ? res
        : { ok: { kind: "object", handle: res } };
    }
    if (msg.kind === "invoke") {
      return normalizeStepReply(host.invoke(msg.receiver, msg.member, msg.invokeKind, msg.args));
    }
    if (msg.kind === "invoke_named") {
      if (typeof host.invokeNamed !== "function") {
        return { err: { kind: "invalid_args", message: "host does not implement invokeNamed" } };
      }
      return normalizeStepReply(host.invokeNamed(msg.receiver, msg.member, msg.invokeKind, msg.positional, msg.named));
    }
    return { err: { kind: "invalid_args", message: `unexpected request kind ${msg.kind}` } };
  } catch (err) {
    if (msg.kind === "file_request") {
      return { file: { kind: "err", error: "io_error", message: err instanceof Error ? err.message : String(err) } };
    }
    return { err: { kind: "denied", message: err instanceof Error ? err.message : String(err) } };
  }
}

async function dispatchHostAsync(host, msg) {
  try {
    if (msg.kind === "file_request") {
      if (!host.filesystem || typeof host.filesystem.handle !== "function") {
        return { file: { kind: "err", error: "denied", message: "filesystem capability not implemented by host" } };
      }
      return { file: await host.filesystem.handle(msg) };
    }
    if (msg.kind === "event_done") {
      if (typeof host.onEventDone !== "function") {
        return { err: { kind: "invalid_args", message: "host raised an event without implementing onEventDone" } };
      }
      return normalizeStepReply(await host.onEventDone(msg));
    }
    if (msg.kind === "get_root") {
      const res = await host.getRoot(msg.name);
      return res && typeof res === "object" && Object.hasOwn(res, "err")
        ? res
        : { ok: { kind: "object", handle: res } };
    }
    if (msg.kind === "invoke") {
      return normalizeStepReply(await host.invoke(msg.receiver, msg.member, msg.invokeKind, msg.args));
    }
    if (msg.kind === "invoke_named") {
      if (typeof host.invokeNamed !== "function") {
        return { err: { kind: "invalid_args", message: "host does not implement invokeNamed" } };
      }
      return normalizeStepReply(await host.invokeNamed(msg.receiver, msg.member, msg.invokeKind, msg.positional, msg.named));
    }
    return { err: { kind: "invalid_args", message: `unexpected request kind ${msg.kind}` } };
  } catch (err) {
    if (msg.kind === "file_request") {
      return { file: { kind: "err", error: "io_error", message: err instanceof Error ? err.message : String(err) } };
    }
    return { err: { kind: "denied", message: err instanceof Error ? err.message : String(err) } };
  }
}

/** A compiled program in progress. `openSession` and `openProject` of `VisualBlood` make one. */
export class Session {
  #call;
  #close;
  #programInfo;

  constructor(call, close, programInfo) {
    this.#call = call;
    this.#close = close;
    this.#programInfo = programInfo;
  }

  /**
   * Runs a public procedure, `Proc` or `Module.Proc`, and returns `{ status, output, diagnostics }`.
   */
  call(entry, ...args) {
    return this.#call(entry, args);
  }

  /** Returns derived `ProgramInfo` (`{ capabilities, handlers, macros }`) for this session. */
  programInfo() {
    return this.#programInfo();
  }

  /** Ends the session. Returns false when it was closed before. */
  close() {
    return this.#close();
  }
}

/** A hosted session driven by Visual Blood's zero-import stepped TLV protocol. */
export class HostedSession {
  #driver;

  constructor(driver) {
    this.#driver = driver;
  }

  /** Returns derived `ProgramInfo` (`{ capabilities, handlers, macros }`). */
  programInfo() {
    return this.#driver.programInfo();
  }

  /** Attaches a host handle to a document/sheet/form module singleton (e.g. `"ThisDocument"`). */
  attachHost(rootName, handle, owns = true) {
    return this.#driver.attachHost(rootName, handle, owns);
  }

  /** Pure synchronous O(1) check whether any alive listener handles `eventName` on `source`. */
  hasListener(source, eventName) {
    return this.#driver.hasListener(source, eventName);
  }

  /** Runs a public procedure synchronously against `host`. */
  call(entry, ...args) {
    return this.#driver.runSync(() => this.#driver.beginCall(entry, args));
  }

  /** Runs a public procedure asynchronously (allowing `await` inside `host` methods). */
  callAsync(entry, ...args) {
    return this.#driver.runAsync(() => this.#driver.beginCall(entry, args));
  }

  /** Dispatches a lifecycle event (`Document_Open`, `DocumentBeforeSave`, etc.) synchronously. */
  raiseEvent(source, eventName, args = []) {
    return this.#driver.runSync(() => this.#driver.beginEvent(source, eventName, args));
  }

  /** Dispatches a lifecycle event asynchronously (allowing `await` inside `host` methods). */
  raiseEventAsync(source, eventName, args = []) {
    return this.#driver.runAsync(() => this.#driver.beginEvent(source, eventName, args));
  }

  /** Requests cooperative cancellation of the current or next stepped call. */
  cancel() {
    return this.#driver.cancel();
  }

  /** Ends the session, draining every remaining live handle and invoking `host.releaseHandle`. */
  close() {
    return this.#driver.close();
  }
}

export class VisualBlood {
  #exports;
  #dead = false;

  /** Takes wasm bytes or a compiled `WebAssembly.Module`. The engine needs zero imports. */
  static async create(source) {
    const module = source instanceof WebAssembly.Module ? source : await WebAssembly.compile(source);
    const instance = await WebAssembly.instantiate(module, {});
    return new VisualBlood(instance.exports);
  }

  constructor(exports) {
    exports.__wasm_call_ctors?.();
    const version = exports.vb_wasm_version() >>> 0;
    if (version !== VERSION) {
      throw new Error(`visualblood.wasm has interface ${version}, but ${VERSION} is needed`);
    }
    this.#exports = exports;
  }

  #assertAlive() {
    if (this.#dead) {
      throw new Error("VisualBlood instance trapped and can no longer be used; create a new instance");
    }
  }

  /** Bytes of linear memory that the instance holds now. Memory grows but never shrinks. */
  get memoryBytes() {
    this.#assertAlive();
    return this.#exports.memory.buffer.byteLength;
  }

  /** Whether this instance has been poisoned by an uncaught WebAssembly trap. */
  get isDead() {
    return this.#dead;
  }

  /** Checks a module without running it. */
  check(source, maxInstructions = 0) {
    return this.#call([source], this.#exports.vb_wasm_check, checkBudget(maxInstructions));
  }

  /**
   * Runs a module. `options` is `{ maxInstructions, entry }`, or the budget alone.
   */
  run(source, options = {}) {
    const { maxInstructions = 0, entry = "" } =
      typeof options === "object" && options !== null ? options : { maxInstructions: options };
    const budget = checkBudget(maxInstructions);
    return entry.length === 0
      ? this.#call([source], this.#exports.vb_wasm_run, budget)
      : this.#call([source, entry], this.#exports.vb_wasm_run_entry, budget);
  }

  /**
   * Unified Office container inspection (`.docm`, `.dotm`, `.xlsm`, `.xlam`, or `vbaProject.bin`).
   * Handles both unlocked and view-locked containers in one call; omits module `source` (`null`)
   * when `view_locked` is true.
   */
  inspectOffice(data, typelibs = TYPELIB.NONE) {
    const res = this.#call([data], this.#exports.vb_wasm_inspect_office, typelibs >>> 0);
    if (res.status !== STATUS.OK) return { status: res.status, info: null, diagnostics: res.diagnostics };
    return { status: res.status, info: JSON.parse(res.output), diagnostics: res.diagnostics };
  }

  /** Compiles a module once and opens a standalone session. */
  openSession(source, { maxInstructions = 0 } = {}) {
    return this.#open(this.#call([source], this.#exports.vb_wasm_session_open, checkBudget(maxInstructions)));
  }

  /** Compiles a multi-module project and opens a standalone session. */
  openProject(modules, { maxInstructions = 0 } = {}) {
    return this.#open(this.#call([packModules(modules)], this.#exports.vb_wasm_session_open_project, checkBudget(maxInstructions)));
  }

  /**
   * Extracts an Office container and opens a zero-import stepped hosted session against `host`.
   * `options` may specify `{ typelibs, sessionId, roots, docHandles, limits }`.
   */
  openOfficeHosted(data, host, options = {}) {
    const config = {
      sessionId: options.sessionId ?? host.sessionId ?? 1n,
      roots: options.roots ?? host.roots ?? [],
      typelibs: options.typelibs ?? TYPELIB.NONE,
      docHandles: options.docHandles,
      limits: options.limits,
      capabilities: options.capabilities,
      onDemandBodies: options.onDemandBodies,
    };
    const res = this.#call([data, serializeConfig(config)], this.#exports.vb_wasm_session_open_office_hosted);
    return this.#openHosted(res, host);
  }

  /** Opens a zero-import stepped hosted session from raw project modules against `host`. */
  openProjectHosted(modules, host, options = {}) {
    const config = {
      sessionId: options.sessionId ?? host.sessionId ?? 1n,
      roots: options.roots ?? host.roots ?? [],
      typelibs: options.typelibs ?? TYPELIB.NONE,
      docHandles: options.docHandles,
      limits: options.limits,
      capabilities: options.capabilities,
      onDemandBodies: options.onDemandBodies,
    };
    const res = this.#call([packModules(modules, true), serializeConfig(config)], this.#exports.vb_wasm_session_open_project_hosted);
    return this.#openHosted(res, host);
  }

  #open(result) {
    if (result.status !== STATUS.OK) return { ...result, session: null };
    let handle;
    try {
      handle = this.#exports.vb_wasm_session_handle();
    } catch (err) {
      this.#dead = true;
      throw err;
    }
    const call = (entry, args) =>
      this.#call([entry, packArgs(args)], (...inputs) => this.#exports.vb_wasm_session_call(handle, ...inputs));
    const programInfo = () => {
      const res = this.#call([], () => this.#exports.vb_wasm_session_program_info(handle));
      return res.status === STATUS.OK ? { status: res.status, info: JSON.parse(res.output), diagnostics: res.diagnostics } : { status: res.status, info: null, diagnostics: res.diagnostics };
    };
    const close = () => {
      this.#assertAlive();
      try {
        return this.#exports.vb_wasm_session_close(handle) === 1;
      } catch (err) {
        this.#dead = true;
        throw err;
      }
    };
    return { ...result, session: new Session(call, close, programInfo) };
  }

  #openHosted(result, host) {
    if (result.status !== STATUS.OK) return { ...result, session: null };
    let handle;
    try {
      handle = this.#exports.vb_wasm_session_handle();
    } catch (err) {
      this.#dead = true;
      throw err;
    }
    const openFsHandles = new Map();
    const fsKey = (fh) => `${toU32(fh?.id ?? 0, "fsHandle.id")}:${toU32(fh?.generation ?? 0, "fsHandle.generation")}`;
    const untrackFs = (fh) => {
      if (!fh || typeof fh !== "object") return false;
      try {
        return openFsHandles.delete(fsKey(fh));
      } catch {
        return false;
      }
    };
    const drainDeadFsHandles = () => {
      if (openFsHandles.size === 0) return;
      const leftovers = [...openFsHandles.values()];
      openFsHandles.clear();
      try {
        releaseAll(host, [], leftovers);
      } catch {}
    };
    const trackFreed = (fsFreed) => {
      if (fsFreed?.length) {
        for (const fh of fsFreed) untrackFs(fh);
      }
    };
    const trackReplyFs = (msg, reply) => {
      if (msg?.kind !== "file_request") return;
      if (msg.op === "open" && reply?.file?.kind === "handle" && reply.file.handle) {
        const fh = reply.file.handle;
        openFsHandles.set(fsKey(fh), {
          id: toU32(fh.id ?? 0, "fsHandle.id"),
          generation: toU32(fh.generation ?? 0, "fsHandle.generation"),
        });
      } else if (msg.op === "close" && reply?.file?.kind === "unit") {
        untrackFs(msg.handle);
      }
    };
    const finalize = (raw) => {
      if (raw.outBytes.length === 0) {
        return {
          status: raw.status,
          output: "",
          diagnostics: raw.diagnostics,
          value: null,
          args: [],
          ended: false,
          errorCode: null,
          errorLine: null,
          vbaErrorNumber: null,
        };
      }
      const fin = decodeStepMessage(raw.outBytes);
      trackFreed(fin.fsFreed);
      releaseAll(host, fin.freed, fin.fsFreed);
      return {
        status: raw.status,
        output: fin.output,
        diagnostics: raw.diagnostics,
        value: fin.value,
        args: fin.args,
        ended: fin.ended,
        errorCode: fin.errorCode,
        errorLine: fin.errorLine,
        vbaErrorNumber: fin.vbaErrorNumber,
      };
    };
    let inFlight = false;
    let pendingClose = false;
    let closed = false;
    const closeNow = () => {
      if (closed) return false;
      closed = true;
      if (this.#dead) {
        drainDeadFsHandles();
        return false;
      }
      let raw;
      try {
        raw = this.#callRaw([], () => this.#exports.vb_wasm_session_close_hosted(handle));
      } catch (err) {
        drainDeadFsHandles();
        throw err;
      }
      if (raw.status !== 1) return false;
      if (raw.outBytes.length > 0) {
        const closedMsg = decodeStepMessage(raw.outBytes);
        trackFreed(closedMsg.fsFreed);
        releaseAll(host, closedMsg.freed, closedMsg.fsFreed);
      }
      return true;
    };
    const safeEncodeReply = (reply) => {
      try {
        if (reply && typeof reply === "object") {
          if (Object.hasOwn(reply, "raise")) {
            const r = reply.raise;
            return encodeRaiseEvent(r.source, r.eventName, r.args ?? []);
          }
          if (Object.hasOwn(reply, "file")) {
            return encodeFileReply(reply.file);
          }
        }
        return encodeHostReply(reply);
      } catch (err) {
        return encodeHostReply({
          err: { kind: "invalid_args", message: err instanceof Error ? err.message : String(err) },
        });
      }
    };
    const driver = {
      programInfo: () => {
        const res = this.#call([], () => this.#exports.vb_wasm_session_program_info(handle));
        return res.status === STATUS.OK
          ? { status: res.status, info: JSON.parse(res.output), diagnostics: res.diagnostics }
          : { status: res.status, info: null, diagnostics: res.diagnostics };
      },
      attachHost: (rootName, h, owns) => {
        const sid = toU64BigInt(h.sessionId ?? h.session_id ?? 0n, "handle.sessionId");
        const oid = toU32(h.objectId ?? h.object_id ?? 0, "handle.objectId");
        const gen = toU32(h.generation ?? 0, "handle.generation");
        return this.#call([rootName], (ptr, len) =>
          this.#exports.vb_wasm_session_attach_host(handle, ptr, len, sid, oid, gen, owns ? 1 : 0)
        );
      },
      hasListener: (source, eventName) => {
        const sid = toU64BigInt(source.sessionId ?? source.session_id ?? 0n, "source.sessionId");
        const oid = toU32(source.objectId ?? source.object_id ?? 0, "source.objectId");
        const gen = toU32(source.generation ?? 0, "source.generation");
        return this.#callRaw([eventName], (ptr, len) =>
          this.#exports.vb_wasm_session_has_listener(handle, sid, oid, gen, ptr, len)
        ).status === 1;
      },
      beginCall: (entry, args) =>
        this.#callRaw([entry, packArgs(args)], (...inputs) => this.#exports.vb_wasm_session_begin_call(handle, ...inputs)),
      beginEvent: (source, eventName, args) => {
        const sid = toU64BigInt(source.sessionId ?? source.session_id ?? 0n, "source.sessionId");
        const oid = toU32(source.objectId ?? source.object_id ?? 0, "source.objectId");
        const gen = toU32(source.generation ?? 0, "source.generation");
        const argsTlv = args.length === 0 ? new Uint8Array(0) : encodeEventArgs(args);
        return this.#callRaw([eventName, argsTlv], (evPtr, evLen, argPtr, argLen) =>
          this.#exports.vb_wasm_session_begin_event(handle, sid, oid, gen, evPtr, evLen, argPtr, argLen)
        );
      },
      step: (reply) => this.#callRaw([safeEncodeReply(reply)], (ptr, len) => this.#exports.vb_wasm_session_step(handle, ptr, len)),
      abortStepAfterReleaseThrow: (msg, releaseErr) => {
        // Complete any mandatory in-flight Close first, then cancel/unwind the active WASM
        // step so the session never remains wedged in "session is in use" and leaks no handles.
        const errText = releaseErr instanceof Error ? releaseErr.message : String(releaseErr);
        let firstReply;
        if (msg.kind === "file_request" && msg.op === "close") {
          untrackFs(msg.handle);
          try {
            if (host?.filesystem?.close) host.filesystem.close(msg.handle);
            else if (host?.filesystem?.handle) host.filesystem.handle(msg);
            else if (host?.releaseFsHandle) host.releaseFsHandle(msg.handle);
          } catch {}
          firstReply = { file: { kind: "unit" } };
        } else if (msg.kind === "file_request") {
          firstReply = { file: { kind: "err", error: "io_error", message: errText } };
        } else {
          firstReply = { err: { kind: "denied", message: errText } };
        }
        try {
          this.#exports.vb_wasm_session_cancel(handle);
        } catch {}
        let raw = driver.step(firstReply);
        let guard = 0;
        while (raw.status === STEP_NEED_HOST && guard < 1024) {
          guard++;
          const next = decodeStepMessage(raw.outBytes);
          trackFreed(next.fsFreed);
          try {
            releaseAll(host, next.freed, next.fsFreed);
          } catch {}
          let nextReply;
          if (next.kind === "file_request" && next.op === "close") {
            untrackFs(next.handle);
            try {
              if (host?.filesystem?.close) host.filesystem.close(next.handle);
              else if (host?.filesystem?.handle) host.filesystem.handle(next);
              else if (host?.releaseFsHandle) host.releaseFsHandle(next.handle);
            } catch {}
            nextReply = { file: { kind: "unit" } };
          } else if (next.kind === "file_request") {
            nextReply = { file: { kind: "err", error: "io_error", message: errText } };
          } else {
            nextReply = { err: { kind: "denied", message: errText } };
          }
          raw = driver.step(nextReply);
        }
        if (raw.outBytes.length > 0) {
          try {
            const fin = decodeStepMessage(raw.outBytes);
            trackFreed(fin.fsFreed);
            releaseAll(host, fin.freed, fin.fsFreed);
          } catch {}
        }
      },
      runSync: (startFn) => {
        if (inFlight) throw new Error("HostedSession already has a call or event in flight");
        inFlight = true;
        try {
          let raw = startFn();
          while (raw.status === STEP_NEED_HOST) {
            const msg = decodeStepMessage(raw.outBytes);
            trackFreed(msg.fsFreed);
            try {
              releaseAll(host, msg.freed, msg.fsFreed);
            } catch (relErr) {
              driver.abortStepAfterReleaseThrow(msg, relErr);
              throw relErr;
            }
            const reply = dispatchHostSync(host, msg);
            trackReplyFs(msg, reply);
            raw = driver.step(reply);
          }
          return finalize(raw);
        } catch (err) {
          if (this.#dead) drainDeadFsHandles();
          throw err;
        } finally {
          inFlight = false;
          if (pendingClose) {
            pendingClose = false;
            closeNow();
          }
        }
      },
      runAsync: async (startFn) => {
        if (inFlight) throw new Error("HostedSession already has a call or event in flight");
        inFlight = true;
        try {
          let raw = startFn();
          while (raw.status === STEP_NEED_HOST) {
            const msg = decodeStepMessage(raw.outBytes);
            trackFreed(msg.fsFreed);
            try {
              releaseAll(host, msg.freed, msg.fsFreed);
            } catch (relErr) {
              driver.abortStepAfterReleaseThrow(msg, relErr);
              throw relErr;
            }
            const reply = await dispatchHostAsync(host, msg);
            trackReplyFs(msg, reply);
            raw = driver.step(reply);
          }
          return finalize(raw);
        } catch (err) {
          if (this.#dead) drainDeadFsHandles();
          throw err;
        } finally {
          inFlight = false;
          if (pendingClose) {
            pendingClose = false;
            closeNow();
          }
        }
      },
      cancel: () => {
        this.#assertAlive();
        try {
          return this.#exports.vb_wasm_session_cancel(handle) === 1;
        } catch (err) {
          this.#dead = true;
          throw err;
        }
      },
      close: () => {
        if (closed) return false;
        if (inFlight) {
          if (pendingClose) return false;
          pendingClose = true;
          driver.cancel();
          return true;
        }
        return closeNow();
      },
    };
    return { ...result, session: new HostedSession(driver) };
  }

  // Any call may grow memory, and growth detaches every older view. Never keep the result.
  #view(ptr, len) {
    return new Uint8Array(this.#exports.memory.buffer, ptr, len);
  }

  #text(ptr, len) {
    return len === 0 ? "" : decoder.decode(this.#view(ptr >>> 0, len >>> 0));
  }

  #copyBytes(ptr, len) {
    return len === 0 ? new Uint8Array(0) : this.#view(ptr >>> 0, len >>> 0).slice();
  }

  #callRaw(inputs, fn, ...rest) {
    this.#assertAlive();
    const encoded = inputs.map((input) => toBytes(input));
    const total = encoded.reduce((sum, bytes) => sum + bytes.length, 0);
    if (total > MAX_INPUT_BYTES) {
      throw new RangeError(`combined inputs exceed maximum size of ${MAX_INPUT_BYTES} bytes`);
    }
    const e = this.#exports;
    const blocks = [];
    const release = () => {
      for (let i = 0; i < blocks.length; i += 2) e.vb_free(blocks[i], blocks[i + 1]);
    };
    try {
      for (const bytes of encoded) {
        const ptr = e.vb_alloc(bytes.length) >>> 0;
        if (ptr === 0) {
          release();
          return { status: STATUS.INTERNAL, outBytes: new Uint8Array(0), diagnostics: "Visual Blood ran out of memory\n" };
        }
        this.#view(ptr, bytes.length).set(bytes);
        blocks.push(ptr, bytes.length);
      }
      const status = fn(...blocks, ...rest) >>> 0;
      const outBytes = this.#copyBytes(e.vb_wasm_out_ptr(), e.vb_wasm_out_len());
      const diagnostics = this.#text(e.vb_wasm_diag_ptr(), e.vb_wasm_diag_len());
      release();
      return { status, outBytes, diagnostics };
    } catch (err) {
      this.#dead = true;
      throw err;
    }
  }

  #call(inputs, fn, ...rest) {
    const raw = this.#callRaw(inputs, fn, ...rest);
    return {
      status: raw.status,
      output: raw.outBytes.length === 0 ? "" : decoder.decode(raw.outBytes),
      diagnostics: raw.diagnostics,
    };
  }
}
