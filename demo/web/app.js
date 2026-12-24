// Starts Visual Blood 98: loads the engine and the programs, and wires the windows together.

import { Drips, paintWallpaper } from "./blood.js";
import { msgBox, openWindow, startDesktop, watchActive } from "./desktop.js";
import { Engine, describe } from "./engine.js";
import { connect, startDungeon, startMines, startSnake } from "./games.js";
import { startGrep } from "./grep.js";
import { edit, startIde } from "./ide.js";
import { loadPrograms, programs, watchSource } from "./programs.js";

/** What Excel returned for the probes, written by tools/reference in this repository. */
const EXCEL_RECORD = "examples/VbaProbes.excel.json";
const RUNAWAY_BUDGET = 1_000_000;

const $ = (id) => document.getElementById(id);
const count = new Intl.NumberFormat("en-US");

async function load(path) {
  const response = await fetch(path);
  if (!response.ok) throw new Error(`${path}: HTTP ${response.status}`);
  return response;
}

async function gzipLength(data) {
  const packed = new Blob([data]).stream().pipeThrough(new CompressionStream("gzip"));
  return (await new Response(packed).arrayBuffer()).byteLength;
}

// ---- 12 cursed probes ----

async function runProbes(engine, excel) {
  if (engine.busy) return;
  $("probes-verdict").textContent = "Asking VBA.";
  const { source, entry } = programs.probes;
  const result = await engine.call("run", source, { entry });
  if (result.status !== 0) {
    $("probes-rows").replaceChildren();
    $("probes-verdict").textContent = `${describe(result).text} ${result.diagnostics}`;
    return;
  }
  const ours = result.output.split("\r\n");
  if (ours.at(-1) === "") ours.pop();
  const theirs = excel.result.rows;
  let matched = 0;
  const rows = Array.from({ length: Math.max(ours.length, theirs.length) }, (_, i) => {
    const same = ours[i] === theirs[i];
    if (same) matched += 1;
    const [name, ...mine] = (ours[i] ?? "(no row)|").split("|");
    const row = document.createElement("tr");
    row.dataset.tone = same ? "" : "bad";
    const head = document.createElement("th");
    head.scope = "row";
    head.textContent = name;
    row.append(head);
    const recorded = (theirs[i] ?? "(no row)|").split("|").slice(1);
    for (const text of [mine.join(" | "), recorded.join(" | "), same ? "MATCH" : "DIFFERS"]) row.insertCell().textContent = text;
    return row;
  });
  $("probes-rows").replaceChildren(...rows);
  const all = matched === rows.length;
  $("probes-verdict").textContent = `${matched}/${rows.length} ${all ? "MATCH \u2014 100% Faithfully Cursed" : "MATCH"}`;
  $("probes-time").textContent = `VBA report ${count.format(Math.round(result.elapsed))} \u00b5s`;
  $("probes-host").textContent =
    `Excel column: a recording of ${excel.reference.host_product} ${excel.reference.office_file_version}, VBA ${excel.reference.vba_engine_version}. Each value follows its VarType.`;
}

// ---- Runaway macro ----

async function launchRunaway(engine) {
  if (engine.busy) return;
  $("runaway-launch").disabled = true;
  $("runaway-status").textContent = "Not responding, on purpose.";
  const result = await engine.call("run", programs.runaway.source, { budget: RUNAWAY_BUDGET });
  $("runaway-launch").disabled = false;
  const time = `${count.format(Math.round(result.elapsed / 100) / 10)} ms`;
  $("runaway-status").textContent = `${describe(result).label} after ${time}`;
  if (result.status === 5) {
    // The module has no host imports, so the macro had nothing to touch a file with.
    await msgBox(
      "skull",
      "Runaway Macro Sandbox",
      `Macro halted at ${count.format(RUNAWAY_BUDGET)} instructions. Zero files touched. No Windows 98 was harmed.\n\nTime to halt: ${time}`,
    );
  } else {
    await msgBox("info", "Runaway Macro Sandbox", `${describe(result).text}\n\n${result.output}${result.diagnostics}`.trim());
  }
}

// ---- Settings that stay in this browser ----

function remembered(key) {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}

function remember(key, value) {
  try {
    localStorage.setItem(key, value);
  } catch {
    // A private window may refuse. The setting then lasts until the page closes.
  }
}

// ---- Start ----

const drips = new Drips();

function setDrips(on) {
  drips.on = on;
  remember("drips", on ? "on" : "off");
  $("toggle-drips").setAttribute("aria-checked", on);
}

function shutDown() {
  $("start-menu").hidden = true;
  $("off").showModal();
}

startDesktop();
paintWallpaper($("wallpaper"));
addEventListener("resize", () => paintWallpaper($("wallpaper")));
setDrips(remembered("drips") !== "off");
$("toggle-drips").onclick = () => setDrips(!drips.on);
$("shut-down").onclick = shutDown;
$("off").onclick = () => $("off").close();
$("bin").onclick = () => msgBox("info", "Recycle Bin", "The Recycle Bin is empty. Blood has no garbage collector.");

try {
  const [wasm, excel] = await Promise.all([
    load("visualblood.wasm").then((r) => r.arrayBuffer()),
    load(EXCEL_RECORD).then((r) => r.json()),
    loadPrograms(load),
  ]);
  const module = await WebAssembly.compile(wasm);
  Engine.module = module;
  $("about-raw").textContent = `${count.format(wasm.byteLength)} bytes`;
  $("about-imports").textContent = WebAssembly.Module.imports(module).length;
  gzipLength(wasm).then((size) => ($("about-gzip").textContent = `${count.format(size)} bytes`));

  startIde();
  document.addEventListener("viewsource", (event) => edit(event.detail));
  for (const button of document.querySelectorAll("[data-edit]")) button.onclick = () => edit(button.dataset.edit);
  $("open-ide").onclick = $("menu-ide").onclick = () => edit($("program").value);

  startGrep();
  const wake = {
    "window-dungeon": connect(startDungeon()),
    "window-snake": connect(startSnake()),
    "window-mines": connect(startMines()),
  };
  watchActive((element) => {
    drips.attach(element);
    wake[element?.id]?.();
  });

  const probeEngine = new Engine();
  const probe = () => runProbes(probeEngine, excel);
  $("window-probes").addEventListener("shown", probe);
  $("probes-again").onclick = probe;
  watchSource((name) => name === "probes" && probe());

  const runawayEngine = new Engine();
  $("runaway-launch").onclick = () => launchRunaway(runawayEngine);

  document.body.dataset.ready = "";
  openWindow("dungeon");
} catch (error) {
  await msgBox("skull", "Visual Blood 98", `The page could not start. ${error.message}`);
}
