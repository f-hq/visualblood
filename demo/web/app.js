// The page: editor, worker control and readouts. The engine itself runs in worker.js.

/** What Excel returned for the probes, written by tools/reference in this repository. */
const EXCEL_RECORD = "examples/VbaProbes.excel.json";

/** A run without a result after this time ends with its worker. */
const DEADLINE_MS = 5000;
const UNLIMITED = 2n ** 64n - 1n;

const PRESETS = {
  hello: {
    file: "hello.bas",
    budget: 1_000_000,
    note: "Debug.Print writes to the Immediate window. That is the whole program.",
  },
  fib: {
    file: "fib_batch.bas",
    budget: 100_000_000,
    note: "Fibonacci(20), one hundred times, without remembering anything. The answer is 676500 every time.",
  },
  loop: {
    file: "infinite_loop.bas",
    budget: 1_000_000,
    note: `The budget ends this program first. Tick "No budget" to end it yourself with Terminate, or wait ${DEADLINE_MS / 1000} seconds and the page will do it.`,
  },
  probes: {
    file: "VbaProbes.bas",
    entry: "VbaProbes.ProbeReport",
    budget: 1_000_000,
    note: "Twelve places where VBA surprises people. Run compares each result with a recording of Microsoft Excel, VBA 7.1.",
  },
};

const OUTCOMES = {
  0: ["Completed", "The program finished."],
  3: ["Invalid source", "The program was refused before it ran."],
  4: ["VBA error", "The program stopped on a VBA error, as written."],
  5: ["Limit reached", "The program was still running. It is not running now."],
  6: ["Unsupported", "Valid VBA that Visual Blood does not support yet."],
  70: ["Internal defect", "This one is our fault."],
};

const $ = (id) => document.getElementById(id);
const count = new Intl.NumberFormat("en-US");
const sources = {};
let excel; // The recorded observation of the probes.

let module;
let worker;
let ready = false;
let active = null; // The run in progress: { id, type, started, timer, frame }.
let nextId = 1;
let ended = 0;
let preset;

function setStatus(text, tone = "") {
  $("p-status").textContent = text;
  $("p-status").dataset.tone = tone;
}

function micros(value) {
  return `${count.format(Math.round(value))} \u00b5s`;
}

function bytes(value) {
  return `${count.format(value)} bytes`;
}

function updateControls() {
  $("run").disabled = !ready || active !== null;
  $("check").disabled = !ready || active !== null;
  $("terminate").disabled = active === null;
}

// ---- Worker ----

function startWorker() {
  ready = false;
  const mine = new Worker("worker.js", { type: "module" });
  worker = mine;
  mine.onmessage = ({ data }) => {
    // A worker that was replaced may still have a message in the queue.
    if (mine === worker) receive(data);
  };
  mine.onerror = (event) => {
    if (mine === worker) receive({ type: "crash", message: event.message || "the worker did not load" });
  };
  mine.postMessage({ type: "load", module });
  updateControls();
}

function receive(data) {
  if (data.type === "ready") {
    ready = true;
    $("p-clock").textContent = micros(data.clockStep);
    $("p-memory").textContent = bytes(data.memoryBytes);
    if ($("p-status").textContent === "Loading") {
      setStatus("Ready");
      $("message").textContent = "Ready. No ActiveX controls were installed.";
    }
    updateControls();
  } else if (data.type === "crash") {
    const wasReady = ready;
    finish();
    show("Engine trap", "bad", "", `${data.message}\n`, "The engine trapped. This one is our fault.");
    // A worker that never loaded would fail again, so only a working one is replaced.
    if (wasReady) replaceWorker();
  } else if (active !== null && data.id === active.id) {
    const checked = active.type === "check";
    // Only the probe report has a recording to compare with.
    const isReport = active.preset === "probes" && /^(VbaProbes\.)?ProbeReport$/i.test(active.entry);
    finish();
    const [label, text] = OUTCOMES[data.status] ?? OUTCOMES[70];
    const ok = data.status === 0;
    $("p-code").textContent = data.status;
    $("p-elapsed").textContent = micros(data.elapsed);
    $("p-memory").textContent = bytes(data.memoryBytes);
    show(
      ok && checked ? "Checked" : label,
      ok ? "" : "bad",
      data.output,
      data.diagnostics,
      ok && checked ? "No objections. Nothing ran." : text,
    );
    if (ok && !checked && isReport) compareWithExcel(data.output);
  }
}

function replaceWorker() {
  worker.terminate();
  ended += 1;
  $("p-killed").textContent = count.format(ended);
  startWorker();
}

// ---- Runs ----

function start(type) {
  if (!ready || active !== null) return;
  const unlimited = $("no-budget").checked;
  if (!unlimited && !$("budget").reportValidity()) return;
  const budget = unlimited ? UNLIMITED : BigInt($("budget").value || 0);
  const entry = $("entry").value.trim();

  active = { id: nextId++, type, preset, entry, started: performance.now() };
  active.timer = setTimeout(() => stop(`No result after ${DEADLINE_MS / 1000} seconds. The page ended the worker.`), DEADLINE_MS);
  active.frame = requestAnimationFrame(tick);
  setStatus("Running", "busy");
  $("p-code").textContent = "";
  showOutput("");
  $("diagnostics").replaceChildren();
  $("message").textContent = type === "run" ? "Running in a worker." : "Checking in a worker.";
  updateControls();
  worker.postMessage({ type, id: active.id, source: $("source").value, budget, entry });
}

/** Shows time passing. This page can do that because the program is not on its thread. */
function tick() {
  if (active === null) return;
  $("p-elapsed").textContent = micros((performance.now() - active.started) * 1000);
  active.frame = requestAnimationFrame(tick);
}

function finish() {
  if (active !== null) {
    clearTimeout(active.timer);
    cancelAnimationFrame(active.frame);
    active = null;
  }
  updateControls();
}

function stop(message) {
  if (active === null) return;
  $("p-elapsed").textContent = micros((performance.now() - active.started) * 1000);
  finish();
  replaceWorker();
  show("Terminated", "bad", "", "", message);
}

// ---- Results ----

function show(label, tone, output, diagnostics, message) {
  setStatus(label, tone);
  $("message").textContent = message;
  showOutput(output);
  const lines = diagnostics.split("\n").filter(Boolean);
  $("diagnostics").replaceChildren(...lines.map(diagnosticItem));

  if ($("msgbox-toggle").checked) {
    $("msgbox-text").textContent = output.trimEnd() || [message, ...lines].join("\n\n");
    $("msgbox-icon").textContent = tone === "bad" ? "\u00d7" : "i";
    $("msgbox-icon").dataset.tone = tone;
    if (!$("msgbox").open) $("msgbox").showModal();
  }
}

/** Shows program text. VBA ends lines with CR LF, and a page shows CR as a stray character. */
function showOutput(text) {
  $("output").textContent = text.replaceAll("\r\n", "\n");
  $("output").hidden = false;
  $("comparison").hidden = true;
}

/** Replaces the plain text of a probe report by a table of its rows beside Excel's. */
function compareWithExcel(output) {
  const ours = output.split("\r\n");
  if (ours.at(-1) === "") ours.pop();
  const theirs = excel.result.rows;
  let matched = 0;
  const rows = Array.from({ length: Math.max(ours.length, theirs.length) }, (_, i) => {
    const same = ours[i] === theirs[i];
    if (same) matched += 1;
    const [name, varType = "", ...value] = (ours[i] ?? "(no row)").split("|");
    const row = document.createElement("tr");
    row.dataset.tone = same ? "" : "bad";
    const head = document.createElement("th");
    head.scope = "row";
    head.textContent = name;
    row.append(head);
    for (const text of [varType, value.join("|"), same ? "agrees" : `gave ${theirs[i] ?? "no row"}`]) {
      row.insertCell().textContent = text;
    }
    return row;
  });
  $("comparison-rows").replaceChildren(...rows);
  $("comparison").scrollTop = 0;
  $("comparison").hidden = false;
  $("output").hidden = true;
  const all = matched === rows.length;
  if (!all) setStatus("Differs", "bad");
  $("message").textContent =
    `${matched} of ${rows.length} rows match ${excel.reference.host_product} ${excel.reference.office_file_version}.` +
    (all ? " 100% faithfully cursed." : "");
}

/** A diagnostic with a position goes to its line when it is pressed. */
function diagnosticItem(text) {
  const item = document.createElement("li");
  const position = /^[^:]*:(\d+):(\d+): /.exec(text);
  if (position === null) {
    item.textContent = text;
    return item;
  }
  const button = document.createElement("button");
  button.type = "button";
  button.textContent = text;
  button.title = "Go to this line";
  button.onclick = () => selectLine(Number(position[1]));
  item.append(button);
  return item;
}

function selectLine(line) {
  const editor = $("source");
  const lines = editor.value.split("\n");
  const at = Math.min(line, lines.length) - 1;
  const from = lines.slice(0, at).reduce((n, text) => n + text.length + 1, 0);
  editor.focus();
  editor.setSelectionRange(from, from + lines[at].length);
  editor.scrollTop = Math.max(0, (at - 3) * parseFloat(getComputedStyle(editor).lineHeight));
  updateCaret();
}

function updateCaret() {
  const before = $("source").value.slice(0, $("source").selectionStart).split("\n");
  $("caret").textContent = `Ln ${before.length}, Col ${before.at(-1).length + 1}`;
}

// ---- Presets ----

function select(name) {
  preset = name;
  const { budget, note, entry = "" } = PRESETS[name];
  for (const tab of document.querySelectorAll("[role=tab]")) {
    const selected = tab.dataset.preset === name;
    tab.setAttribute("aria-selected", selected);
    tab.tabIndex = selected ? 0 : -1;
    if (selected) $("editor-panel").setAttribute("aria-labelledby", tab.id);
  }
  $("source").value = sources[name];
  $("source").scrollTop = 0;
  $("source").setSelectionRange(0, 0);
  $("entry").value = entry;
  $("budget").value = budget;
  $("no-budget").checked = false;
  $("budget").disabled = false;
  $("note").textContent = note;
  updateCaret();
}

for (const tab of document.querySelectorAll("[role=tab]")) {
  tab.onclick = () => {
    sources[preset] = $("source").value; // Edits stay with their tab until the page closes.
    select(tab.dataset.preset);
  };
  tab.onkeydown = (event) => {
    const step = { ArrowRight: 1, ArrowLeft: -1 }[event.key];
    if (step === undefined) return;
    const tabs = [...document.querySelectorAll("[role=tab]")];
    const next = tabs[(tabs.indexOf(tab) + step + tabs.length) % tabs.length];
    next.click();
    next.focus();
  };
}

$("run").onclick = () => start("run");
$("check").onclick = () => start("check");
$("terminate").onclick = () => stop("Worker terminated. The tab did not notice.");
$("no-budget").onchange = () => { $("budget").disabled = $("no-budget").checked; };
$("source").onkeydown = (event) => {
  if (event.key === "F5" || (event.key === "Enter" && (event.ctrlKey || event.metaKey))) {
    event.preventDefault();
    start("run");
  }
};
$("entry").onkeydown = (event) => {
  if (event.key === "Enter" || event.key === "F5") {
    event.preventDefault();
    start("run");
  }
};
for (const name of ["keyup", "pointerup", "input"]) $("source").addEventListener(name, updateCaret);

// ---- Loading ----

async function load(path) {
  const response = await fetch(path);
  if (!response.ok) throw new Error(`${path}: HTTP ${response.status}`);
  return response;
}

async function gzipLength(data) {
  const packed = new Blob([data]).stream().pipeThrough(new CompressionStream("gzip"));
  return (await new Response(packed).arrayBuffer()).byteLength;
}

try {
  const [wasm] = await Promise.all([
    load("visualblood.wasm").then((r) => r.arrayBuffer()),
    load(EXCEL_RECORD).then(async (r) => { excel = await r.json(); }),
    ...Object.entries(PRESETS).map(async ([name, { file }]) => {
      sources[name] = (await (await load(`examples/${file}`)).text()).replaceAll("\r\n", "\n");
    }),
  ]);
  select("hello");
  module = await WebAssembly.compile(wasm);
  $("p-raw").textContent = bytes(wasm.byteLength);
  $("p-imports").textContent = WebAssembly.Module.imports(module).length;
  startWorker();
  $("p-gzip").textContent = bytes(await gzipLength(wasm));
} catch (error) {
  setStatus("Not loaded", "bad");
  $("message").textContent = `The page could not load the engine. ${error.message}`;
}
