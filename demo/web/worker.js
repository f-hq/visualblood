// Runs the engine away from the page. The page stops a run by terminating this worker.
import { VisualBlood } from "./visualblood.mjs";

let engine;
/** The program that `open` compiled, or null. */
let session = null;

function perform({ type, source, entry, budget: maxInstructions, args }) {
  switch (type) {
    case "check":
      return engine.check(source, maxInstructions);
    case "run":
      return engine.run(source, { maxInstructions, entry });
    case "open": {
      session?.close();
      const opened = engine.openSession(source, { maxInstructions });
      session = opened.session;
      return { status: opened.status, output: opened.output, diagnostics: opened.diagnostics };
    }
    case "invoke":
      if (session === null) throw new Error("no program is open");
      return session.call(entry, ...args);
  }
}

/** The smallest step of `performance.now()` that this worker observes, in microseconds. */
function clockStep() {
  let step = Infinity;
  for (let i = 0; i < 5; i++) {
    const start = performance.now();
    let now = start;
    while (now === start) now = performance.now();
    step = Math.min(step, now - start);
  }
  return step * 1000;
}

self.onmessage = async ({ data }) => {
  try {
    if (data.type === "load") {
      engine = await VisualBlood.create(data.module);
      postMessage({ type: "ready", clockStep: clockStep(), memoryBytes: engine.memoryBytes });
      return;
    }
    const start = performance.now();
    // The wrapper takes a new view of linear memory after every call into the module.
    const result = perform(data);
    const elapsed = (performance.now() - start) * 1000;
    postMessage({ type: "result", id: data.id, ...result, elapsed, memoryBytes: engine.memoryBytes });
  } catch (error) {
    // A trap leaves the instance unusable, so the page replaces this worker.
    postMessage({ type: "crash", id: data.id, message: String(error) });
  }
};
