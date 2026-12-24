// One engine in one worker. The page stays free, and it can end a program at any moment.

export class Engine {
  static #module;

  /** The compiled module that every worker shares. */
  static set module(value) {
    Engine.#module = value;
  }

  /** Smallest step of the worker's clock in microseconds, once a worker has started. */
  clockStep = 0;
  memoryBytes = 0;
  #worker = null;
  #ready = null;
  #nextId = 1;
  #pending = null; // The call in progress: { id, resolve, timer, started }.

  get busy() {
    return this.#pending !== null;
  }

  /**
   * Checks or runs a source and resolves to
   * `{ status, output, diagnostics, elapsed, memoryBytes }`. `ended` is set instead of `status`
   * when the worker stopped first: "terminated", "deadline" or "crash".
   */
  call(type, source, { entry = "", budget = 1_000_000n, deadline = 5000 } = {}) {
    return this.#request({ type, source, entry, budget: BigInt(budget) }, deadline);
  }

  /**
   * Compiles a source once and keeps it in the worker for `invoke`. It replaces the program that
   * was there. The budget holds for each call. The result is as for `call`.
   */
  open(source, { budget = 1_000_000n, deadline = 5000 } = {}) {
    return this.#request({ type: "open", source, budget: BigInt(budget) }, deadline);
  }

  /** Runs a public procedure of the open program. A worker that ended has taken the program along. */
  invoke(entry, args, { deadline = 5000 } = {}) {
    return this.#request({ type: "invoke", entry, args }, deadline);
  }

  async #request(message, deadline) {
    if (this.busy) throw new Error("the engine is busy");
    const id = this.#nextId++;
    const result = new Promise((resolve) => {
      this.#pending = { id, resolve, started: performance.now(), timer: 0 };
    });
    await this.#start();
    if (this.#pending?.id === id) {
      this.#pending.started = performance.now();
      this.#pending.timer = setTimeout(() => this.#end("deadline"), deadline);
      this.#worker.postMessage({ ...message, id });
    }
    return result;
  }

  /** Ends the program in progress with its worker. The next call starts another one. */
  terminate() {
    if (this.busy) this.#end("terminated");
  }

  #start() {
    this.#ready ??= new Promise((resolve) => {
      const worker = new Worker("worker.js", { type: "module" });
      this.#worker = worker;
      worker.onmessage = ({ data }) => {
        // A worker that was replaced may still have a message in the queue.
        if (worker !== this.#worker) return;
        if (data.type === "ready") {
          this.clockStep = data.clockStep;
          this.memoryBytes = data.memoryBytes;
          resolve();
        } else if (data.type === "crash") {
          this.#end("crash", data.message);
          resolve();
        } else if (data.id === this.#pending?.id) {
          this.memoryBytes = data.memoryBytes;
          this.#settle(data);
        }
      };
      worker.onerror = (event) => {
        if (worker !== this.#worker) return;
        this.#end("crash", event.message || "the worker did not load");
        resolve();
      };
      worker.postMessage({ type: "load", module: Engine.#module });
    });
    return this.#ready;
  }

  #end(ended, message = "") {
    this.#worker?.terminate();
    this.#worker = null;
    this.#ready = null;
    const elapsed = this.busy ? (performance.now() - this.#pending.started) * 1000 : 0;
    this.#settle({ ended, output: "", diagnostics: message && `${message}\n`, elapsed });
  }

  #settle(result) {
    if (!this.busy) return;
    const { resolve, timer } = this.#pending;
    clearTimeout(timer);
    this.#pending = null;
    resolve(result);
  }
}

const OUTCOMES = {
  0: ["Completed", "The program finished."],
  3: ["Invalid source", "The program was refused before it ran."],
  4: ["VBA error", "The program stopped on a VBA error, as written."],
  5: ["Limit reached", "The program was still running. It is not running now."],
  6: ["Unsupported", "Valid VBA that Visual Blood does not support yet."],
  70: ["Internal defect", "This one is our fault."],
  terminated: ["Terminated", "Worker terminated. The desktop did not notice."],
  deadline: ["Terminated", "No result before the deadline. The page ended the worker."],
  crash: ["Engine trap", "The engine trapped. This one is our fault."],
};

/** A short label and a sentence for a result. */
export function describe(result) {
  const [label, text] = OUTCOMES[result.ended ?? result.status] ?? OUTCOMES[70];
  return { ok: result.status === 0, label, text };
}
