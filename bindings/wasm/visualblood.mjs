// JavaScript wrapper for visualblood.wasm. It works in Node, in a page and in a worker.
//
// A run is synchronous and cannot be interrupted from its own thread. Run untrusted source in a
// worker and terminate the worker to stop it.

/** Status of a check or run. The `vb` program uses the same numbers as exit codes. */
export const STATUS = Object.freeze({
  OK: 0,
  INVALID: 3,
  VBA_ERROR: 4,
  LIMIT: 5,
  UNSUPPORTED: 6,
  INTERNAL: 70,
});

const VERSION = 5;
const MAX_INPUT_BYTES = 64 * 1024 * 1024;
const encoder = new TextEncoder();
const decoder = new TextDecoder("utf-8", { ignoreBOM: true });

function checkBudget(maxInstructions) {
  if (typeof maxInstructions === "bigint") {
    if (maxInstructions < 0n || maxInstructions > 0xFFFFFFFFFFFFFFFFn) {
      throw new RangeError("maxInstructions must be an unsigned 64-bit integer");
    }
    return maxInstructions;
  }
  if (typeof maxInstructions !== "number" || !Number.isInteger(maxInstructions) || maxInstructions < 0 || !Number.isSafeInteger(maxInstructions)) {
    throw new RangeError("maxInstructions must be a non-negative integer");
  }
  return BigInt(maxInstructions);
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

const MODULE_KINDS = Object.freeze({ standard: 0, class: 1 });

/** Each module as its kind and two lengths in four bytes each, and then its name and its source. */
function packModules(modules) {
  const parts = modules.map(({ name = "", kind = "standard", source }) => {
    if (!Object.hasOwn(MODULE_KINDS, kind)) throw new TypeError(`unknown module kind "${kind}"`);
    return { kind: MODULE_KINDS[kind], name: toBytes(name), source: toBytes(source) };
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

/** A compiled program in progress. `openSession` and `openProject` of `VisualBlood` make one. */
export class Session {
  #call;
  #close;

  constructor(call, close) {
    this.#call = call;
    this.#close = close;
  }

  /**
   * Runs a public procedure, `Proc` or `Module.Proc`, and returns `{ status, output, diagnostics }`.
   *
   * There is one argument for each parameter, which must be ByVal. Arguments go in as text and the
   * engine converts them, so a Variant parameter gets a String. A `Uint8Array` is UTF-8 text. After `STATUS.VBA_ERROR` the
   * session goes on. After `STATUS.LIMIT` or `STATUS.INTERNAL` every later call fails.
   */
  call(entry, ...args) {
    return this.#call(entry, args);
  }

  /** Ends the session. Returns false when it was closed before. */
  close() {
    return this.#close();
  }
}

export class VisualBlood {
  #exports;
  #dead = false;

  /** Takes wasm bytes or a compiled `WebAssembly.Module`. The engine needs no imports. */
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
   *
   * A budget of 0 selects the engine default. `entry` names a public procedure without
   * parameters, as `Proc` or `Module.Proc`. Without it the public `Sub Main` runs. The value of a
   * Function follows the program's own text in `output`.
   */
  run(source, options = {}) {
    const { maxInstructions = 0, entry = "" } = typeof options === "object" && options !== null ? options : { maxInstructions: options };
    const budget = checkBudget(maxInstructions);
    return entry.length === 0
      ? this.#call([source], this.#exports.vb_wasm_run, budget)
      : this.#call([source, entry], this.#exports.vb_wasm_run_entry, budget);
  }

  /**
   * Compiles a module once and keeps it, with its module-level variables, for any number of calls.
   *
   * The result is that of a check, with a `Session` in `session`, or null there after a failure.
   * The budget holds for each call. Close a session that is no longer needed: its memory lives in
   * the instance, where JavaScript cannot collect it.
   */
  openSession(source, { maxInstructions = 0 } = {}) {
    return this.#open(this.#call([source], this.#exports.vb_wasm_session_open, checkBudget(maxInstructions)));
  }

  /**
   * The same for a project. Each module is `{ name, kind, source }`. `kind` is "standard", which is
   * the default, or "class". `name` appears in diagnostics and may be a file name. The module is
   * called what its `Attribute VB_Name` says, or else `name` without folder and extension.
   */
  openProject(modules, { maxInstructions = 0 } = {}) {
    return this.#open(this.#call([packModules(modules)], this.#exports.vb_wasm_session_open_project, checkBudget(maxInstructions)));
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
    const call = (entry, args) => this.#call([entry, packArgs(args)], (...inputs) => this.#exports.vb_wasm_session_call(handle, ...inputs));
    const close = () => {
      this.#assertAlive();
      try {
        return this.#exports.vb_wasm_session_close(handle) === 1;
      } catch (err) {
        this.#dead = true;
        throw err;
      }
    };
    return { ...result, session: new Session(call, close) };
  }

  // Any call may grow memory, and growth detaches every older view. Never keep the result.
  #view(ptr, len) {
    return new Uint8Array(this.#exports.memory.buffer, ptr, len);
  }

  #text(ptr, len) {
    return len === 0 ? "" : decoder.decode(this.#view(ptr >>> 0, len >>> 0));
  }

  // If a call traps, poison the instance so subsequent calls fail cleanly instead of reading corrupt state.
  #call(inputs, fn, ...rest) {
    this.#assertAlive();
    const encoded = inputs.map((input) => toBytes(input));
    const total = encoded.reduce((sum, bytes) => sum + bytes.length, 0);
    if (total > MAX_INPUT_BYTES) {
      throw new RangeError(`combined inputs exceed maximum size of ${MAX_INPUT_BYTES} bytes`);
    }
    const e = this.#exports;
    const blocks = []; // Pointer and length of each input, as `fn` takes them.
    const release = () => {
      for (let i = 0; i < blocks.length; i += 2) e.vb_free(blocks[i], blocks[i + 1]);
    };
    try {
      for (const bytes of encoded) {
        const ptr = e.vb_alloc(bytes.length) >>> 0;
        if (ptr === 0) {
          release();
          return { status: STATUS.INTERNAL, output: "", diagnostics: "out of WebAssembly memory\n" };
        }
        this.#view(ptr, bytes.length).set(bytes);
        blocks.push(ptr, bytes.length);
      }
      const status = fn(...blocks, ...rest) >>> 0;
      release();
      return {
        status,
        output: this.#text(e.vb_wasm_out_ptr(), e.vb_wasm_out_len()),
        diagnostics: this.#text(e.vb_wasm_diag_ptr(), e.vb_wasm_diag_len()),
      };
    } catch (err) {
      this.#dead = true;
      throw err;
    }
  }
}
