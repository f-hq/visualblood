// Plays the desktop in headless Chrome, with real pointer and key events:
//   node demo/blood-ui/test_page.mjs [folder for screenshots]
// The assembled site must be in target/web. CHROME names another browser.
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import { tmpdir } from "node:os";
import { extname, join, normalize } from "node:path";
import { fileURLToPath } from "node:url";

const site = fileURLToPath(new URL("../../target/web/", import.meta.url));
const shots = process.argv[2];
if (shots) mkdirSync(shots, { recursive: true });
const sleep = (ms) => new Promise((done) => setTimeout(done, ms));

const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".mjs": "text/javascript", ".css": "text/css", ".wasm": "application/wasm", ".json": "application/json", ".bas": "text/plain" };
const server = createServer((request, response) => {
  let path = join(site, normalize(new URL(request.url, "http://site").pathname));
  if (path.endsWith("/")) path += "index.html";
  if (!existsSync(path)) return response.writeHead(404).end();
  // Like demo/web/serve.sh: these two give the page its fine clock.
  response.setHeader("Cross-Origin-Opener-Policy", "same-origin");
  response.setHeader("Cross-Origin-Embedder-Policy", "require-corp");
  response.writeHead(200, { "Content-Type": TYPES[extname(path)] ?? "application/octet-stream" }).end(readFileSync(path));
});
await new Promise((done) => server.listen(0, "127.0.0.1", done));
const base = `http://127.0.0.1:${server.address().port}`;

// ---- Chrome ----

const profile = mkdtempSync(join(tmpdir(), "vb98-chrome-"));
const chrome = spawn(process.env.CHROME ?? "google-chrome", [
  "--headless=new", "--remote-debugging-port=0", `--user-data-dir=${profile}`, "--no-first-run", "--disable-extensions", "about:blank",
], { stdio: ["ignore", "ignore", "pipe"] });
const endpoint = await new Promise((done, failed) => {
  let text = "";
  chrome.on("error", failed);
  chrome.on("exit", () => failed(Error(`Chrome did not start.\n${text}`)));
  chrome.stderr.on("data", (part) => {
    text += part;
    const found = text.match(/listening on (ws:\S+)/);
    if (found) done(found[1]);
  });
});
const socket = new WebSocket(endpoint);
await new Promise((done) => socket.addEventListener("open", done));

let serial = 0;
const waiting = new Map();
const problems = [];
socket.addEventListener("message", ({ data }) => {
  const m = JSON.parse(data);
  if (m.id) {
    const { done, failed } = waiting.get(m.id);
    waiting.delete(m.id);
    return m.error ? failed(Error(m.error.message)) : done(m.result);
  }
  if (m.method === "Runtime.exceptionThrown") problems.push(m.params.exceptionDetails.exception?.description ?? m.params.exceptionDetails.text);
  if (m.method === "Runtime.consoleAPICalled" && ["error", "warning"].includes(m.params.type)) problems.push(m.params.args.map((a) => a.value ?? a.description).join(" "));
  if (m.method === "Log.entryAdded" && ["error", "warning"].includes(m.params.entry.level)) problems.push(`${m.params.entry.text} ${m.params.entry.url ?? ""}`);
});

function call(method, params = {}, sessionId = undefined) {
  const id = ++serial;
  socket.send(JSON.stringify({ id, method, params, sessionId }));
  return new Promise((done, failed) => waiting.set(id, { done, failed }));
}

// Everything that the page paints as text ends up here, so the test reads what a visitor reads.
const RECORDER = `{
  const { fillRect, fillText } = CanvasRenderingContext2D.prototype;
  window.painted = [];
  window.paints = 0;
  CanvasRenderingContext2D.prototype.fillRect = function (x, y, w, h) {
    if (x === 0 && y === 0 && w === this.canvas.width && h === this.canvas.height) { window.painted = []; window.paints++; }
    return fillRect.call(this, x, y, w, h);
  };
  CanvasRenderingContext2D.prototype.fillText = function (text, ...rest) {
    window.painted.push(text);
    return fillText.call(this, text, ...rest);
  };
}`;

class Page {
  static async open(path, width, height, phone, features = []) {
    const page = new Page();
    const { targetId } = await call("Target.createTarget", { url: "about:blank", newWindow: true });
    page.session = (await call("Target.attachToTarget", { targetId, flatten: true })).sessionId;
    page.phone = phone;
    for (const domain of ["Page", "Runtime", "Log"]) await page.call(`${domain}.enable`);
    await page.call("Emulation.setDeviceMetricsOverride", { width, height, deviceScaleFactor: phone ? 3 : 1, mobile: phone });
    // Without this, only one of the pages would get animation frames and keyboard focus.
    await page.call("Emulation.setFocusEmulationEnabled", { enabled: true });
    if (phone) await page.call("Emulation.setTouchEmulationEnabled", { enabled: true });
    await page.call("Emulation.setEmulatedMedia", { features });
    await page.call("Page.addScriptToEvaluateOnNewDocument", { source: RECORDER });
    await page.call("Page.navigate", { url: base + path });
    return page;
  }
  call(method, params) { return call(method, params, this.session); }
  async eval(expression) {
    const { result, exceptionDetails } = await this.call("Runtime.evaluate", { expression, returnByValue: true, awaitPromise: true });
    if (exceptionDetails) throw Error(exceptionDetails.exception?.description ?? exceptionDetails.text);
    return result.value;
  }
  async until(expression, what = expression) {
    for (let i = 0; i < 200; i++) {
      if (await this.eval(expression)) return;
      await sleep(25);
    }
    if (shots) await this.shot("failed");
    assert.fail(`never happened: ${what}`);
  }
  /** Waits until the page shows a text that contains `words`. */
  reads(words) { return this.until(`painted.join("\\n").includes(${JSON.stringify(words)})`, words); }
  place(name) {
    return this.eval(`(() => {
      const b = [...document.querySelectorAll("#desk button")].reverse().find((b) => b.ariaLabel.trim() === ${JSON.stringify(name)});
      if (!b) return null;
      const r = b.getBoundingClientRect();
      return { x: r.x + r.width / 2, y: r.y + r.height / 2 };
    })()`);
  }
  async click(name, button = "left") {
    const at = await this.place(name);
    assert(at, `no control "${name}"`);
    if (this.phone) {
      await this.call("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: [at] });
      await this.call("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
      return;
    }
    const buttons = button === "right" ? 2 : 1;
    await this.call("Input.dispatchMouseEvent", { type: "mouseMoved", ...at });
    await this.call("Input.dispatchMouseEvent", { type: "mousePressed", ...at, button, buttons, clickCount: 1 });
    await this.call("Input.dispatchMouseEvent", { type: "mouseReleased", ...at, button, buttons: 0, clickCount: 1 });
  }
  key(type, key, code, text) {
    const windowsVirtualKeyCode = { Enter: 13, Escape: 27, End: 35, ArrowUp: 38, ArrowRight: 39, ArrowDown: 40, ArrowLeft: 37, Backspace: 8 }[key];
    return this.call("Input.dispatchKeyEvent", { type, key, code, text, windowsVirtualKeyCode });
  }
  async tap(key, code = key, text = undefined) {
    await this.key("keyDown", key, code, text);
    await this.key("keyUp", key, code);
  }
  picture() { return this.eval(`document.getElementById("picture").toDataURL()`); }
  async shot(name) {
    if (!shots) return;
    const { data } = await this.call("Page.captureScreenshot", { format: "png" });
    writeFileSync(join(shots, `${name}.png`), Buffer.from(data, "base64"));
  }
}

const still = [{ name: "prefers-reduced-motion", value: "reduce" }];

async function ready(page) {
  await page.until(`document.documentElement?.dataset.ready === "yes"`, "the page starts");
  await page.reads("VBA Scratchpad");
}

async function desktop() {
  const page = await Page.open("/blood-ui/", 1280, 800, false, still);
  await ready(page);
  await page.shot("desk");
  const imports = await page.eval(`fetch("vb98.wasm").then((r) => r.arrayBuffer()).then((b) => WebAssembly.compile(b)).then((m) => WebAssembly.Module.imports(m).length)`);
  assert.equal(imports, 0);

  await page.click("Dungeon 3D");
  await page.reads("raycaster3d.bas");
  const start = await page.picture();
  await page.key("keyDown", "ArrowUp", "ArrowUp");
  const before = await page.eval("paints");
  await sleep(1000);
  const rate = await page.eval("paints") - before;
  await page.reads(" FPS. raycaster3d.bas compiled once, in ");
  const timing = await page.eval(`painted.find((t) => t.startsWith("VBA frame"))`);
  assert.match(timing, /^VBA frame \d+\.\d\d ms, median \d+\.\d\d ms, \d+ FPS\./);
  assert(rate >= 10, `only ${rate} pictures in a second`);
  await page.key("keyUp", "ArrowUp", "ArrowUp");
  await sleep(120);
  const walked = await page.picture();
  assert.notEqual(walked, start, "a held arrow key walks");
  await sleep(200);
  assert.equal(await page.picture(), walked, "the walk ends with the key");
  await page.tap("d", "KeyD");
  await sleep(80);
  assert.notEqual(await page.picture(), walked, "D turns");
  await page.shot("dungeon");
  console.log(`Dungeon 3D: ${rate} pictures in one second of walking. The window says: ${timing}`);

  await page.click("Minimize");
  await page.click("Blood Snake 98");
  await page.reads("Press an arrow key to start");
  const waits = await page.picture();
  await page.tap("ArrowRight");
  await sleep(400);
  await page.reads("snake.bas compiled once, in ");
  assert.notEqual(await page.picture(), waits, "the snake moves by itself");
  await page.shot("snake");
  // Up and to the left takes it off the worksheet.
  await page.tap("ArrowUp");
  await page.reads("You left the worksheet.");
  await page.shot("snake-over");
  assert.equal(await page.eval(`document.getElementById("access-overlay").getAttribute("role")`), "dialog");
  await page.tap("Enter");
  await page.reads("Press an arrow key to start");

  await page.click("BloodSweeper 98");
  await page.reads("Right click marks a cell");
  await page.click("Row 1, column 1: covered", "right");
  await page.reads("009");
  await page.click("Row 5, column 5: covered");
  await page.until(`!!document.querySelector('[aria-label^="Row 5, column 5: open"]')`, "a cell opens");
  await page.reads("VBA frame ");
  await page.shot("mines");

  await page.click("12 Cursed Probes");
  await page.reads("12/12 MATCH");
  await page.shot("probes");

  await page.click("vbgrep 98");
  await page.reads(`2,118 of 41,600 lines contain "ERROR"`);
  await page.click("NEEDLE_A");
  await page.reads(`42 of 41,600 lines contain "NEEDLE_A"`);
  // The focus puts the caret at the end, so the selection comes after it.
  await page.eval(`document.querySelector("#access input").focus()`);
  await sleep(50);
  await page.eval(`document.querySelector("#access input").select()`);
  await page.call("Input.insertText", { text: "svc-17" });
  await page.tap("Enter", "Enter", "\r");
  await page.reads(`1,318 of 41,600 lines contain "svc-17"`);
  await page.shot("vbgrep");
  console.log(`vbgrep 98: ${await page.eval(`painted.find((t) => t.includes("MiB/s"))`)}`);

  await page.click("VBA Scratchpad");
  await page.click("Run");
  await page.until(`painted.filter((t) => t.includes("Hello, Visual Blood")).length === 2`, "hello.bas prints");
  await page.click(`Debug.Print "Hello, Visual Blood"`);
  await page.until(`document.activeElement.tagName === "INPUT" && document.activeElement.value.includes("Debug.Print")`, "a line becomes a text field");
  await page.tap("End");
  await page.tap("Enter", "Enter", "\r");
  await page.until(`document.activeElement.tagName === "INPUT" && document.activeElement.value === ""`, "Enter makes a new line");
  await page.call("Input.insertText", { text: "Debug.Print 6 * 7" });
  await page.click("Run");
  await page.until(`painted.includes("42")`, "the typed line runs");
  await page.shot("scratchpad");
  await page.click("infinite_loop.bas");
  await page.click("Run");
  await page.reads("Halted at 1000000 instructions");
  await page.click("Close");

  await page.click("Start");
  await page.reads("Start blood drips");
  await page.shot("start-menu");
  await page.click("Start blood drips");
  await page.click("Dungeon 3D");
  await sleep(1500);
  await page.shot("drips");
}

async function phone() {
  const page = await Page.open("/blood-ui/", 390, 844, true, still);
  await ready(page);
  await page.shot("phone-desk");
  assert.equal(await page.eval("document.documentElement.scrollWidth"), 390);

  await page.click("Dungeon 3D");
  await page.reads("VBA frame ");
  const start = await page.picture();
  await page.click("Up");
  await sleep(500);
  assert.notEqual(await page.picture(), start, "a tap on Up walks");
  await page.shot("phone-dungeon");
  await page.click("Close");

  await page.click("Blood Snake 98");
  await page.reads("Press an arrow key to start");
  await page.click("Down");
  await page.reads("VBA frame ");
  await page.shot("phone-snake");
  await page.click("Close");

  await page.click("BloodSweeper 98");
  await page.click("Flags");
  await page.click("Row 2, column 3: covered");
  await page.reads("009");
  await page.click("Flags");
  await page.click("Row 8, column 8: covered");
  await page.until(`!!document.querySelector('[aria-label^="Row 8, column 8: open"]')`, "a cell opens");
  await page.shot("phone-mines");
  await page.click("Close");

  await page.click("12 Cursed Probes");
  await page.reads("12/12 MATCH");
  await page.shot("phone-probes");
  await page.click("Close");
  await page.click("vbgrep 98");
  await page.click("svc-17");
  await page.reads(`1,318 of 41,600 lines contain "svc-17"`);
  await page.shot("phone-vbgrep");
  await page.click("Close");
  await page.click("VBA Scratchpad");
  await page.click("Fib");
  await page.click("Run");
  await page.reads("676500");
  await page.shot("phone-scratchpad");
}

/** The HTML desktop at /, whose games run in sessions of the engine's own module. */
async function htmlDesktop() {
  const page = await Page.open("/", 1280, 800, false, still);
  const readout = (name) => `document.querySelector("#window-${name} .timing").textContent`;
  const hold = async (key, code, ms) => {
    await page.key("keyDown", key, code);
    await sleep(ms);
    await page.key("keyUp", key, code);
  };
  await page.until(`${readout("dungeon")}.startsWith("VBA frame")`, "the first dungeon frame");
  assert.match(await page.eval(`document.querySelector("#window-dungeon .timing").title`), /^raycaster3d\.bas compiled once, in \d/);
  await hold("ArrowRight", "ArrowRight", 1000);
  const timing = await page.eval(readout("dungeon"));
  assert.match(timing, /^VBA frame \d+\.\d\d ms, median \d+\.\d\d ms, \d+ FPS$/);
  console.log(`HTML desktop, Dungeon 3D: ${timing}`);

  await page.eval(`document.querySelector('.shortcuts [data-open="snake"]').click()`);
  await page.until(`${readout("snake")}.startsWith("VBA frame")`, "the first snake frame");
  await page.tap("ArrowRight");
  await sleep(500);
  console.log(`HTML desktop, Blood Snake 98: ${await page.eval(readout("snake"))}`);

  // F5 in the editor compiles the changed source, and the window plays it.
  await page.eval(`document.querySelector("#window-snake .view-source").click()`);
  await page.until(`document.getElementById("source").value.includes("Press an arrow key to start")`, "the editor opens snake.bas");
  await page.eval(`(() => {
    const source = document.getElementById("source");
    source.value = source.value.replace("Press an arrow key to start", "Edited and compiled again");
    source.dispatchEvent(new Event("input", { bubbles: true }));
    document.getElementById("run").click();
  })()`);
  await page.until(`document.querySelector("#window-snake .hint").textContent === "Edited and compiled again"`, "the edited program runs");

  await page.eval(`document.querySelector('.shortcuts [data-open="grep"]').click()`);
  const answers = (words) => page.until(`document.querySelector("#window-grep .verdict").textContent === ${JSON.stringify(words)}`, words);
  await answers(`2,118 of 41,600 lines contain "ERROR"`);
  await page.eval(`document.querySelector("#window-grep .needle").select()`);
  await page.call("Input.insertText", { text: "timeout" });
  await page.tap("Enter", "Enter", "\r");
  await answers(`0 of 41,600 lines contain "timeout"`);
  await page.eval(`(() => { document.querySelector("#window-grep .needle").value = "NEEDLE_A"; document.querySelector("#window-grep .search").click(); })()`);
  await answers(`42 of 41,600 lines contain "NEEDLE_A"`);
  console.log(`HTML desktop, vbgrep 98: ${await page.eval(`document.querySelector("#window-grep .speed").textContent`)}`);
  await page.shot("html-vbgrep");
  // An edited vbgrep.bas searches again by itself.
  await page.eval(`document.querySelector("#window-grep .view-source").click()`);
  await page.eval(`(() => {
    const source = document.getElementById("source");
    source.value = source.value.replace("CountMatches = count", "CountMatches = -count");
    source.dispatchEvent(new Event("input", { bubbles: true }));
    document.getElementById("run").click();
  })()`);
  await answers(`-42 of 41,600 lines contain "NEEDLE_A"`);
}

async function links() {
  const page = await Page.open("/", 1280, 800, false, still);
  await page.until(`!!document.querySelector('a[href="./blood-ui/"]')`, "the HTML desktop links here");
  await page.call("Page.navigate", { url: `${base}/blood-ui/` });
  await ready(page);
  await page.eval(`document.querySelector("header a").click()`);
  await page.until(`location.pathname === "/"`, "the way back");
}

let bell;
const late = new Promise((_, failed) => { bell = setTimeout(() => failed(Error("the check took more than 60 seconds")), 60_000); });
try {
  await Promise.race([late, Promise.all([desktop(), phone(), htmlDesktop(), links()])]);
  assert.deepEqual(problems, [], "the console stays empty");
  console.log("Browser check: PASS (Blood desktop, phone, HTML desktop and links, no console errors)");
} catch (error) {
  console.error(error, problems);
  process.exitCode = 1;
} finally {
  clearTimeout(bell);
  chrome.removeAllListeners("exit");
  await call("Browser.close").catch(() => {});
  if (chrome.exitCode === null) await new Promise((done) => chrome.once("exit", done));
  socket.close();
  server.close();
  rmSync(profile, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
}
