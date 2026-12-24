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

const VERSION = 2;
const encoder = new TextEncoder();
const decoder = new TextDecoder("utf-8", { ignoreBOM: true });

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
    return this.#call(this.#exports.vb_wasm_check, source, maxInstructions);
  }

  /** Runs the public `Sub Main` of a module. A budget of 0 selects the engine default. */
  run(source, maxInstructions = 0) {
    return this.#call(this.#exports.vb_wasm_run, source, maxInstructions);
  }

  // Any call may grow memory, and growth detaches every older view. Never keep the result.
  #view(ptr, len) {
    return new Uint8Array(this.#exports.memory.buffer, ptr, len);
  }

  #text(ptr, len) {
    return len === 0 ? "" : decoder.decode(this.#view(ptr >>> 0, len >>> 0));
  }

  // If a call traps, the exception passes through and the instance must not be used again.
  #call(fn, source, maxInstructions) {
    const e = this.#exports;
    const bytes = typeof source === "string" ? encoder.encode(source) : source;
    const ptr = e.vb_alloc(bytes.length) >>> 0;
    if (ptr === 0) {
      return { status: STATUS.INTERNAL, output: "", diagnostics: "out of WebAssembly memory\n" };
    }
    this.#view(ptr, bytes.length).set(bytes);
    const status = fn(ptr, bytes.length, BigInt(maxInstructions)) >>> 0;
    e.vb_free(ptr, bytes.length);
    return {
      status,
      output: this.#text(e.vb_wasm_out_ptr(), e.vb_wasm_out_len()),
      diagnostics: this.#text(e.vb_wasm_diag_ptr(), e.vb_wasm_diag_len()),
    };
  }
}
