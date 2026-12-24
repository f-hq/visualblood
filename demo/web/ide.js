// Visual Blood 6.0: the editor for every program on the desktop.

import { msgBox, openWindow, setTitle } from "./desktop.js";
import { Engine, describe } from "./engine.js";
import { applySource, programs } from "./programs.js";

/** These have no Main. Their window calls Frame. */
const GAMES = new Set(["dungeon", "snake", "mines"]);
const UNLIMITED = 2n ** 64n - 1n;
const KEYWORDS = new Set(
  ("and as attribute boolean byref byval call case const debug dim do double else elseif empty end eqv err error exit " +
    "explicit false for function get goto if imp in integer is let long loop mod next not nothing null on option or " +
    "preserve print private public redim resume select set step string sub then to true until variant wend while with xor").split(" "),
);
const TOKEN = /('.*)|("(?:[^"]|"")*"?)|(\b\d[\d.]*\b)|([A-Za-z_]\w*)/g;

const $ = (id) => document.getElementById(id);
const count = new Intl.NumberFormat("en-US");
const engine = new Engine();
let current = "hello";

const microseconds = (value) => `${count.format(Math.round(value))} \u00b5s`;

// ---- Editor ----

/** Colours the text behind the transparent editor. */
function colour() {
  const text = $("source").value;
  const parts = [];
  let done = 0;
  for (const match of text.matchAll(TOKEN)) {
    const kind = match[1] ? "comment" : match[2] ? "string" : match[3] ? "number" : KEYWORDS.has(match[0].toLowerCase()) ? "keyword" : "";
    if (kind === "") continue;
    const span = document.createElement("span");
    span.className = kind;
    span.textContent = match[0];
    parts.push(text.slice(done, match.index), span);
    done = match.index + match[0].length;
  }
  // The last line break needs something after it to take up a line.
  parts.push(`${text.slice(done)}\n`);
  $("colours").replaceChildren(...parts);
  follow();
}

function follow() {
  $("colours").scrollTop = $("source").scrollTop;
  $("colours").scrollLeft = $("source").scrollLeft;
}

function showCaret() {
  const before = $("source").value.slice(0, $("source").selectionStart).split("\n");
  $("caret").textContent = `Ln ${before.length}, Col ${before.at(-1).length + 1}`;
}

function selectLine(line) {
  const editor = $("source");
  const lines = editor.value.split("\n");
  const at = Math.min(line, lines.length) - 1;
  const from = lines.slice(0, at).reduce((n, text) => n + text.length + 1, 0);
  editor.focus();
  editor.setSelectionRange(from, from + lines[at].length);
  editor.scrollTop = Math.max(0, (at - 3) * parseFloat(getComputedStyle(editor).lineHeight));
  showCaret();
}

/** Opens a program in the editor. */
export function edit(name) {
  current = name;
  const program = programs[name];
  $("program").value = name;
  $("source").value = program.draft;
  $("source").scrollTop = 0;
  $("source").setSelectionRange(0, 0);
  $("entry").value = program.entry ?? "";
  $("entry").placeholder = GAMES.has(name) ? "Frame, from its window" : "Main";
  $("budget").value = program.budget ?? 1_000_000;
  $("no-budget").checked = false;
  $("budget").disabled = false;
  $("run-label").textContent = isLive() ? "Apply & Run" : "Run";
  setTitle("ide", `Visual Blood 6.0 - [${program.file} (Code)]`);
  colour();
  showCaret();
  markChanged();
  openWindow("ide");
}

/** Whether Run hands the source to the program's own window. */
function isLive() {
  const program = programs[current];
  return GAMES.has(current)
    ? $("entry").value.trim() === ""
    : current === "probes" && $("entry").value.trim().toLowerCase() === program.entry.toLowerCase();
}

function markChanged() {
  const program = programs[current];
  $("restore").disabled = program.draft === program.original && program.source === program.original;
}

// ---- Runs ----

function setStatus(text, tone = "") {
  $("p-status").textContent = text;
  $("p-status").dataset.tone = tone;
}

function setBusy(busy) {
  $("run").disabled = $("check").disabled = $("program").disabled = busy;
  $("terminate").disabled = !busy;
}

function show(result, text, label = describe(result).label) {
  setStatus(label, describe(result).ok ? "" : "bad");
  $("p-code").textContent = result.status ?? "none";
  $("p-elapsed").textContent = microseconds(result.elapsed);
  $("p-memory").textContent = `${count.format(engine.memoryBytes)} bytes`;
  $("p-clock").textContent = microseconds(engine.clockStep);
  $("message").textContent = text;
  // VBA ends lines with CR LF, and a page shows CR as a stray character.
  $("output").textContent = result.output.replaceAll("\r\n", "\n");
  $("diagnostics").replaceChildren(...result.diagnostics.split("\n").filter(Boolean).map(diagnosticItem));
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

async function start(type) {
  if (engine.busy) return;
  const unlimited = $("no-budget").checked;
  if (!unlimited && !$("budget").reportValidity()) return;
  const source = $("source").value;
  const entry = $("entry").value.trim();
  const live = type === "run" && isLive();

  setBusy(true);
  setStatus("Running", "busy");
  $("p-code").textContent = $("output").textContent = "";
  $("diagnostics").replaceChildren();
  $("message").textContent = "Working in a worker.";
  const started = performance.now();
  const clock = setInterval(() => {
    $("p-elapsed").textContent = microseconds((performance.now() - started) * 1000);
  }, 50);
  // A live program is checked here first, so that a typing error stays in the editor.
  const result = await engine.call(live ? "check" : type, source, {
    entry,
    budget: unlimited ? UNLIMITED : BigInt($("budget").value),
  });
  clearInterval(clock);
  setBusy(false);

  const { ok, text } = describe(result);
  if (ok && live) {
    show(result, `Applied to ${programs[current].file}. The window runs your version now.`, "Applied");
    applySource(current, source);
    markChanged();
    openWindow(programs[current].window);
  } else {
    show(result, ok && type === "check" ? "No objections. Nothing ran." : text, ok && type === "check" ? "Checked" : undefined);
    if ($("show-box").checked) {
      const lines = result.output.trimEnd() || [text, result.diagnostics.trim()].filter(Boolean).join("\n\n");
      msgBox(ok ? "info" : "drop", programs[current].file, lines);
    }
  }
}

export function startIde() {
  for (const [name, { file }] of Object.entries(programs)) $("program").add(new Option(file, name));
  $("program").onchange = () => edit($("program").value);
  $("run").onclick = () => start("run");
  $("check").onclick = () => start("check");
  $("terminate").onclick = () => engine.terminate();
  $("restore").onclick = () => {
    applySource(current, programs[current].original);
    edit(current);
  };
  $("entry").oninput = () => ($("run-label").textContent = isLive() ? "Apply & Run" : "Run");
  $("no-budget").onchange = () => ($("budget").disabled = $("no-budget").checked);
  $("source").oninput = () => {
    programs[current].draft = $("source").value;
    colour();
    markChanged();
  };
  $("source").onscroll = follow;
  for (const event of ["keyup", "pointerup", "input"]) $("source").addEventListener(event, showCaret);
  $("window-ide").addEventListener("keydown", (event) => {
    const isRun = event.key === "F5" || (event.key === "Enter" && (event.ctrlKey || event.metaKey || event.target === $("entry")));
    if (!isRun) return;
    event.preventDefault();
    start("run");
  });
}
