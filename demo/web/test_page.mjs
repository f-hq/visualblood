// Plays the desktop in headless Chrome, with real pointer and key events:
//   node demo/web/test_page.mjs [folder for screenshots]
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

// Everything that the page writes ends up here, so the test reads what a visitor reads. Each frame
// starts with the wallpaper, which is as large as the canvas.
const RECORDER = `{
  const { drawImage } = CanvasRenderingContext2D.prototype;
  window.painted = [];
  window.paints = 0;
  CanvasRenderingContext2D.prototype.drawImage = function (...all) {
    if (all.length === 5 && all[3] === this.canvas.width) { window.painted = []; window.paints++; }
    return drawImage.apply(this, all);
  };
  CanvasRenderingContext2D.prototype.fillText = () => console.error("a smooth text on the page");
  import("/font.mjs").then(({ Pen }) => {
    const { write } = Pen.prototype;
    Pen.prototype.write = function (ctx, text, ...rest) {
      window.painted.push(text);
      return write.call(this, ctx, text, ...rest);
    };
  });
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
  /** The icon of an application is the first control with its name. */
  icon(name) {
    return this.eval(`(() => {
      const b = [...document.querySelectorAll("#desk button")].find((b) => b.ariaLabel.trim() === ${JSON.stringify(name)});
      const r = b.getBoundingClientRect();
      return { x: r.x + r.width / 2, y: r.y + r.height / 2 };
    })()`);
  }
  /** Opens an application from the Start menu. */
  async open(name) {
    await this.click("Start");
    await this.until(`!!document.querySelector('#access-overlay [aria-label="Shut Down..."]')`, "the Start menu opens");
    await this.click(name);
  }
  async mouse(type, at, button, clickCount) {
    const buttons = type === "mousePressed" ? (button === "right" ? 2 : 1) : 0;
    await this.call("Input.dispatchMouseEvent", { type, ...at, button, buttons, clickCount });
  }
  /** Presses and releases a mouse button at a point, `times` in a row. */
  async press(at, button = "left", times = 1) {
    await this.call("Input.dispatchMouseEvent", { type: "mouseMoved", ...at });
    for (let i = 1; i <= times; i++) {
      await this.mouse("mousePressed", at, button, i);
      await this.mouse("mouseReleased", at, button, i);
    }
  }
  async drag(from, dx, dy) {
    await this.call("Input.dispatchMouseEvent", { type: "mouseMoved", ...from });
    await this.mouse("mousePressed", from, "left", 1);
    for (const part of [0.3, 0.7, 1]) {
      await this.call("Input.dispatchMouseEvent", { type: "mouseMoved", x: from.x + dx * part, y: from.y + dy * part, button: "left", buttons: 1 });
    }
    await this.mouse("mouseReleased", { x: from.x + dx, y: from.y + dy }, "left", 1);
  }
  async click(name, button = "left") {
    const at = await this.place(name);
    assert(at, `no control "${name}"`);
    if (this.phone) {
      await this.call("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: [at] });
      await this.call("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
      return;
    }
    await this.press(at, button);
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
  await page.reads("Recycle Bin");
}

async function desktop() {
  const page = await Page.open("/", 1280, 800, false, still);
  await ready(page);
  // The canvas is the whole window: no part of the page is HTML that a visitor sees.
  assert.deepEqual(await page.eval(`(() => {
    const r = document.getElementById("picture").getBoundingClientRect();
    return [r.x, r.y, r.width, r.height, document.querySelectorAll("header, a, img, svg").length, document.body.innerText.trim()];
  })()`), [0, 0, 1280, 800, 0, ""]);
  const imports = await page.eval(`fetch("vb98.wasm").then((r) => r.arrayBuffer()).then((b) => WebAssembly.compile(b)).then((m) => WebAssembly.Module.imports(m).length)`);
  assert.equal(imports, 0);
  await page.reads("0 imports \u00b7 Pure Blood");
  await page.until(`painted.some((t) => /^\\d{1,2}:\\d\\d [AP]M$/.test(t))`, "the clock");

  // The dungeon is open from the start.
  await page.reads("raycaster3d.bas compiled once, in ");
  await page.shot("dungeon");
  const start = await page.picture();
  await page.key("keyDown", "ArrowUp", "ArrowUp");
  const before = await page.eval("paints");
  await sleep(1000);
  const rate = await page.eval("paints") - before;
  await page.reads(" FPS");
  const timing = await page.eval(`painted.find((t) => t.startsWith("VBA frame"))`);
  assert.match(timing, /^VBA frame \d+\.\d\d ms, median \d+\.\d\d ms, \d+ FPS$/);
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
  console.log(`Dungeon 3D: ${rate} pictures in one second of walking. The window says: ${timing}`);

  await page.open("Blood Snake 98");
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

  await page.open("BloodSweeper 98");
  await page.reads("Right click marks a cell");
  await page.click("Row 1, column 1: covered", "right");
  await page.until(`!!document.querySelector('[aria-label="Row 1, column 1: flag"]')`, "a right click sets a flag");
  await page.shot("mines");
  await page.click("Row 1, column 1: flag", "right");
  await page.until(`!!document.querySelector('[aria-label="Row 1, column 1: covered"]')`, "a right click takes the flag away");
  await page.click("Row 5, column 5: covered");
  await page.until(`!!document.querySelector('[aria-label^="Row 5, column 5: open"]')`, "a cell opens");
  await page.reads("VBA frame ");
  // Three windows are on the desk, and all of them can be seen.
  await page.reads("Blood Snake 98 - Sheet1");
  await page.shot("three-windows");
}

async function programs() {
  const page = await Page.open("/", 1280, 800, false, still);
  await ready(page);
  await page.click("Close");
  await page.open("12 Cursed Probes");
  await page.reads("12/12 MATCH");
  await page.shot("probes");
  // The table has its own colours and nothing between them, so no letter on it is smooth.
  await page.call("Emulation.setDeviceMetricsOverride", { width: 1280, height: 800, deviceScaleFactor: 2, mobile: false });
  await page.call("Input.dispatchMouseEvent", { type: "mouseMoved", x: 700, y: 40 });
  await page.until(`document.getElementById("picture").width === 2560`, "a screen with small pixels");
  const colours = await page.eval(`(() => {
    const cells = document.getElementById("picture").getContext("2d").getImageData(${2 * 390}, ${2 * 250}, 700, 400).data;
    const seen = new Set();
    for (let i = 0; i < cells.length; i += 4) seen.add(cells.slice(i, i + 3).join());
    return [...seen].sort();
  })()`);
  assert.deepEqual(colours, ["0,0,0", "11,107,39", "216,208,209", "255,255,255"], "only black, green, the lines and white");
  await page.shot("probes-sharp");
  await page.call("Emulation.setDeviceMetricsOverride", { width: 1280, height: 800, deviceScaleFactor: 1, mobile: false });

  await page.open("vbgrep 98");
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
  console.log(`vbgrep 98: ${await page.eval(`painted[painted.indexOf("MiB/s") - 1]`)} MiB/s`);

  await page.open("Runaway Macro");
  await page.click("Launch macro");
  await page.reads("Macro halted at 1,000,000 instructions.");
  await page.shot("runaway");
  await page.tap("Enter");
  await page.reads("Halted after ");

  await page.open("VBA Scratchpad");
  await page.click("Run");
  await page.until(`painted.includes("Hello, Visual Blood")`, "hello.bas prints");
  await page.click(`Debug.Print "Hello, Visual Blood"`);
  await page.until(`document.activeElement.tagName === "INPUT" && document.activeElement.value.includes("Debug.Print")`, "a line becomes a text field");
  await page.tap("End");
  await page.tap("Enter", "Enter", "\r");
  await page.until(`document.activeElement.tagName === "INPUT" && document.activeElement.value === ""`, "Enter makes a new line");
  await page.call("Input.insertText", { text: "Debug.Print 6 * 7" });
  await page.click("Run");
  await page.until(`painted.includes("42")`, "the typed line runs");
  await page.shot("scratchpad");
  // A line that is longer than the window follows the caret to its end and back.
  const long = `' ${"0123456789 ".repeat(20)}`;
  await page.eval(`document.querySelector("#access input").focus()`);
  await sleep(50);
  await page.call("Input.insertText", { text: long });
  const field = (what) => page.eval(`document.querySelector("#access input").${what}`);
  await page.until(`document.querySelector("#access input").scrollLeft > 100`, "the end of a long line can be seen");
  assert.equal(await field(`scrollWidth > 7 * ${long.length}`), true, "a letter is 7 points wide");
  await page.eval(`document.querySelector("#access input").setSelectionRange(0, 0)`);
  await page.until(`document.querySelector("#access input").scrollLeft === 0`, "the start of a long line can be seen");
  await page.click("hello.bas");
  await page.click("infinite_loop.bas");
  await page.click("Run");
  await page.reads("Halted at 1,000,000 instructions");

  // An edited game runs in its window.
  await page.click("infinite_loop.bas");
  await page.click("snake.bas");
  await page.reads("Apply & Run");
  await page.shot("source");
  await page.click("Apply & Run");
  await page.reads("Blood Snake 98 - Sheet1");
}

/** What a visitor of 1998 did with the mouse on a desktop. */
async function mouse() {
  const page = await Page.open("/", 1280, 800, false, []);
  await ready(page);
  await page.click("Close");
  const home = await page.icon("vbgrep 98");
  await page.press(home);
  await sleep(100);
  assert.equal(await page.eval(`painted.includes("vbgrep 98 - server.log")`), false, "one click only selects");
  await page.shot("icon-selected");
  await page.tap("Enter");
  await page.reads("vbgrep 98 - server.log");
  await page.click("Close");
  await sleep(500);
  await page.press(home, "left", 2);
  await page.reads("vbgrep 98 - server.log");

  // The title bar moves its window.
  const close = await page.place("Close");
  await page.drag({ x: close.x - 300, y: close.y }, 120, -60);
  const moved = await page.place("Close");
  assert.deepEqual([moved.x - close.x, moved.y - close.y], [120, -60], "the window follows its title bar");
  await page.click("Minimize");
  await page.until(`!painted.includes("vbgrep 98 - server.log")`, "the window is minimized");
  await page.click("vbgrep 98");
  await page.reads("vbgrep 98 - server.log");
  await page.click("Close");

  await page.drag(home, 560, 130);
  const away = await page.icon("vbgrep 98");
  assert.deepEqual([away.x - home.x, away.y - home.y], [560, 130], "the icon goes along");
  const bare = { x: 420, y: 560 };
  await page.press(bare, "right");
  await page.reads("Arrange Icons");
  await page.shot("desk-menu");
  await page.click("Arrange Icons");
  await page.until(`!painted.includes("Arrange Icons")`, "the menu closes");
  assert.deepEqual(await page.icon("vbgrep 98"), home, "Arrange Icons puts it back");

  await page.press(bare, "right");
  await page.reads("Refresh");
  await page.tap("Escape");
  await page.until(`!painted.includes("Refresh")`, "Escape closes the menu");
  await page.press(home, "right");
  await page.reads("View .bas Source");
  await page.shot("icon-menu");
  await page.press(bare);
  await page.until(`!painted.includes("View .bas Source")`, "a click beside the menu closes it");
  await page.press(home, "right");
  await page.click("View .bas Source");
  await page.reads("VBA Scratchpad - [vbgrep.bas (Code)]");
  await page.click("Close");
  await page.press(bare, "right");
  await page.click("About Visual Blood 98");
  await page.reads("Packed with gzip");
  await page.until(`painted.some((t) => / bytes$/.test(t))`, "the size of the module");
  await page.shot("about");

  // The desktop follows the size of the browser window.
  await page.call("Emulation.setDeviceMetricsOverride", { width: 1000, height: 640, deviceScaleFactor: 1.5, mobile: false });
  await page.until(`document.getElementById("picture").width === 1500`, "the canvas has the new size");
  await page.reads("Packed with gzip");
  const edge = await page.place("Close");
  assert(edge.x < 1000, "the window stays on the desk");
  await page.shot("resized");

  // Blood drips from the title bar until the menu stops it.
  const drops = await page.picture();
  await sleep(700);
  assert.notEqual(await page.picture(), drops, "the drips move");
  await page.open("Blood Drips");
  await sleep(250);
  const dry = await page.picture();
  await sleep(400);
  assert.equal(await page.picture(), dry, "the drips are off");
}

async function phone() {
  const page = await Page.open("/", 390, 844, true, still);
  await ready(page);
  assert.equal(await page.eval("document.documentElement.scrollWidth"), 390);
  await page.reads("VBA frame ");
  const start = await page.picture();
  await page.click("Up");
  await sleep(500);
  assert.notEqual(await page.picture(), start, "a tap on Up walks");
  // A finger that stays on Up walks on and is no right click.
  const up = await page.place("Up");
  await page.call("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: [up] });
  await sleep(700);
  const early = await page.picture();
  await sleep(300);
  assert.notEqual(await page.picture(), early, "a held button walks on");
  await page.call("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
  await page.shot("phone-dungeon");
  await page.click("Close");
  await page.shot("phone-desk");

  // One tap on an icon opens it.
  await page.click("Blood Snake 98");
  await page.reads("Press an arrow key to start");
  await page.click("Down");
  await page.reads("VBA frame ");
  await page.shot("phone-snake");
  await page.click("Close");

  await page.click("BloodSweeper 98");
  await page.click("Flags");
  await page.click("Row 2, column 3: covered");
  await page.until(`!!document.querySelector('[aria-label="Row 2, column 3: flag"]')`, "a tap sets a flag");
  await page.click("Flags");
  // A long touch is the right button.
  const cell = await page.place("Row 9, column 1: covered");
  await page.call("Input.dispatchTouchEvent", { type: "touchStart", touchPoints: [cell] });
  await page.until(`!!document.querySelector('[aria-label="Row 9, column 1: flag"]')`, "a long touch sets a flag");
  await page.call("Input.dispatchTouchEvent", { type: "touchEnd", touchPoints: [] });
  await page.click("Row 8, column 8: covered");
  await page.until(`!!document.querySelector('[aria-label^="Row 8, column 8: open"]')`, "a cell opens");
  await page.shot("phone-mines");
  await page.click("Close");

  await page.click("12 Cursed Probes");
  await page.reads("12/12 MATCH");
  await page.click("Close");
  await page.click("vbgrep 98");
  await page.click("svc-17");
  await page.reads(`1,318 of 41,600 lines contain "svc-17"`);
  await page.shot("phone-vbgrep");
  await page.click("Close");
  await page.click("VBA Scratchpad");
  await page.click("hello.bas");
  await page.click("fib_batch.bas");
  await page.click("Run");
  await page.reads("676500");
  await page.shot("phone-scratchpad");
}

let bell;
const late = new Promise((_, failed) => { bell = setTimeout(() => failed(Error("the check took more than 60 seconds")), 60_000); });
try {
  await Promise.race([late, Promise.all([desktop(), programs(), mouse(), phone()])]);
  assert.deepEqual(problems, [], "the console stays empty");
  console.log("Browser check: PASS (games, programs, mouse and phone, no console errors)");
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
