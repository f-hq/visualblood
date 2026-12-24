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

const VERSION = 4;
const encoder = new TextEncoder();
const decoder = new TextDecoder("utf-8", { ignoreBOM: true });

/** Each argument as its length in four bytes, the lowest first, and then its UTF-8 text. */
function packArgs(args) {
  const texts = args.map((arg) => (arg instanceof Uint8Array ? arg : encoder.encode(String(arg))));
  const packed = new Uint8Array(texts.reduce((size, text) => size + 4 + text.length, 0));
  const view = new DataView(packed.buffer);
  let at = 0;
  for (const text of texts) {
    view.setUint32(at, text.length, true);
    packed.set(text, at + 4);
    at += 4 + text.length;
  }
  return packed;
}

/** A compiled program that is in progress. `VisualBlood.openSession` makes one. */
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

  /** Bytes of linear memory that the instance holds now. Memory grows but never shrinks. */
  get memoryBytes() {
    return this.#exports.memory.buffer.byteLength;
  }

  /** Checks a module without running it. */
  check(source, maxInstructions = 0) {
    return this.#call([source], this.#exports.vb_wasm_check, BigInt(maxInstructions));
  }

  /**
   * Runs a module. `options` is `{ maxInstructions, entry }`, or the budget alone.
   *
   * A budget of 0 selects the engine default. `entry` names a public procedure without
   * parameters, as `Proc` or `Module.Proc`. Without it the public `Sub Main` runs. The value of a
   * Function follows the program's own text in `output`.
   */
  run(source, options = {}) {
    const { maxInstructions = 0, entry = "" } = typeof options === "object" ? options : { maxInstructions: options };
    return entry.length === 0
      ? this.#call([source], this.#exports.vb_wasm_run, BigInt(maxInstructions))
      : this.#call([source, entry], this.#exports.vb_wasm_run_entry, BigInt(maxInstructions));
  }

  /**
   * Compiles a module once and keeps it, with its module-level variables, for any number of calls.
   *
   * The result is that of a check, with a `Session` in `session`, or null there after a failure.
   * The budget holds for each call. Close a session that is no longer needed: its memory lives in
   * the instance, where JavaScript cannot collect it.
   */
  openSession(source, { maxInstructions = 0 } = {}) {
    const result = this.#call([source], this.#exports.vb_wasm_session_open, BigInt(maxInstructions));
    if (result.status !== STATUS.OK) return { ...result, session: null };
    const handle = this.#exports.vb_wasm_session_handle();
    const call = (entry, args) => this.#call([entry, packArgs(args)], (...inputs) => this.#exports.vb_wasm_session_call(handle, ...inputs));
    const close = () => this.#exports.vb_wasm_session_close(handle) === 1;
    return { ...result, session: new Session(call, close) };
  }

  // Any call may grow memory, and growth detaches every older view. Never keep the result.
  #view(ptr, len) {
    return new Uint8Array(this.#exports.memory.buffer, ptr, len);
  }

  #text(ptr, len) {
    return len === 0 ? "" : decoder.decode(this.#view(ptr >>> 0, len >>> 0));
  }

  // If a call traps, the exception passes through and the instance must not be used again.
  #call(inputs, fn, ...rest) {
    const e = this.#exports;
    const blocks = []; // Pointer and length of each input, as `fn` takes them.
    const release = () => {
      for (let i = 0; i < blocks.length; i += 2) e.vb_free(blocks[i], blocks[i + 1]);
    };
    for (const input of inputs) {
      const bytes = typeof input === "string" ? encoder.encode(input) : input;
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
  }
}
