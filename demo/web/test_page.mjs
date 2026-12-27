// Plays the desktop in headless Chrome and Firefox, with real pointer, touch and key events:
//   node demo/web/test_page.mjs [--chrome | --firefox] [folder for screenshots]
// The assembled site must be in target/web. CHROME and FIREFOX name other programs. Without an option
// both browsers play, and Firefox is left out if this machine has none.
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import { extname, join, normalize } from "node:path";
import { fileURLToPath } from "node:url";
import { openChrome, openFirefox } from "./browsers.mjs";

const site = fileURLToPath(new URL("../../target/web/", import.meta.url));
const options = process.argv.slice(2).filter((a) => a.startsWith("--"));
const shots = process.argv.slice(2).find((a) => !a.startsWith("--"));
if (shots) mkdirSync(shots, { recursive: true });
const sleep = (ms) => new Promise((done) => setTimeout(done, ms));

const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".mjs": "text/javascript", ".css": "text/css", ".wasm": "application/wasm", ".json": "application/json", ".bas": "text/plain", ".svg": "image/svg+xml", ".png": "image/png" };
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

/** The browser that plays now. */
let browser;

// Everything that the page writes ends up here, so the test reads what a visitor reads. Each frame
// starts with the wallpaper, which is as large as the canvas.
const RECORDER = `{
  const { drawImage } = CanvasRenderingContext2D.prototype;
  window.painted = [];
  window.paints = 0;
  window.opened = [];
  window.open = (url, target, features) => { window.opened.push({ url, target, features }); return null; };
  CanvasRenderingContext2D.prototype.drawImage = function (...all) {
    if (all.length === 5 && all[3] === this.canvas.width) { window.painted = []; window.paints++; }
    return drawImage.apply(this, all);
  };
  CanvasRenderingContext2D.prototype.fillText = () => console.error("a smooth text on the page");
  // The empty page before the first one has no files. The live site is on https.
  if (location.protocol.startsWith("http")) import("/font.mjs").then(({ Pen }) => {
    const { write } = Pen.prototype;
    Pen.prototype.write = function (ctx, text, ...rest) {
      window.painted.push(text);
      return write.call(this, ctx, text, ...rest);
    };
  });
}`;

/** Script that finds the pixels of the dungeon in a part of its picture that have one of some colours. */
const dots = (x, y, w, h, colours) => `(() => {
  const b = [...document.querySelectorAll("#desk button")].find((b) => b.ariaLabel.trim() === "New game").getBoundingClientRect();
  // The picture begins 31 points under the top of this button. Each of its pixels has 4 points.
  const copy = new OffscreenCanvas(${w}, ${h}).getContext("2d", { willReadFrequently: true });
  copy.imageSmoothingEnabled = false;
  copy.drawImage(document.getElementById("picture"), Math.round(b.x) + 1 + ${x * 4}, Math.round(b.y) + 31 + ${y * 4}, ${w * 4}, ${h * 4}, 0, 0, ${w}, ${h});
  const { data } = copy.getImageData(0, 0, ${w}, ${h}), out = [];
  for (let i = 0; i < ${w * h}; i++) {
    if (${JSON.stringify(colours)}.includes(data[i * 4] << 16 | data[i * 4 + 1] << 8 | data[i * 4 + 2])) out.push(i);
  }
  return out;
})()`;
const ORB = dots(70, 62, 20, 8, [0xff4d50, 0xcc1a2f]);

class Page {
  static async open(path, width, height, isPhone, isStill = false) {
    const page = new Page();
    page.phone = isPhone;
    page.tab = await browser.page({ width, height, isPhone, isStill, before: RECORDER });
    await page.tab.goto(base + path);
    return page;
  }
  eval(expression) { return this.tab.eval(expression); }
  resize(width, height, sharpness) { return this.tab.resize(width, height, sharpness); }
  type(text) { return this.tab.type(text); }
  touch(at) { return this.tab.touch(at); }
  move(at) { return this.tab.move(at); }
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
  /** Presses and releases a mouse button at a point, `times` in a row. */
  async press(at, button = "left", times = 1) {
    await this.move(at);
    for (let i = 1; i <= times; i++) {
      await this.tab.down(at, button, i);
      await this.tab.up(at, button, i);
    }
  }
  async drag(from, dx, dy) {
    await this.move(from);
    await this.tab.down(from, "left", 1);
    for (const part of [0.3, 0.7, 1]) await this.move({ x: from.x + dx * part, y: from.y + dy * part });
    await this.tab.up({ x: from.x + dx, y: from.y + dy }, "left", 1);
  }
  async click(name, button = "left") {
    const at = await this.place(name);
    assert(at, `no control "${name}"`);
    if (this.phone) {
      await this.touch(at);
      await this.touch(null);
      return;
    }
    await this.press(at, button);
  }
  key(type, key, code) { return this.tab.key(type, key, code); }
  async tap(key, code = key) {
    await this.key("keyDown", key, code);
    await this.key("keyUp", key, code);
  }
  /** A short number for all that is above the taskbar, whose clock goes on by itself. */
  /** Where the map of the dungeon has the colour of the player. The dawn below the last row has it too. */
  player() { return this.eval(dots(133, 3, 24, 23, [0xf6e8cc])); }
  /** How much of the orb is over the hand. */
  async orb() { return (await this.eval(ORB)).length; }
  picture() {
    return this.eval(`(() => {
      const c = document.getElementById("picture");
      const height = Math.round(c.height * 0.95);
      const copy = new OffscreenCanvas(c.width, height).getContext("2d", { willReadFrequently: true });
      copy.drawImage(c, 0, 0);
      const { data } = copy.getImageData(0, 0, c.width, height);
      const words = new Uint32Array(data.buffer);
      let sum = 7;
      for (let i = 0; i < words.length; i++) sum = (Math.imul(sum, 31) + words[i]) | 0;
      return sum;
    })()`);
  }
  async shot(name) {
    if (!shots) return;
    writeFileSync(join(shots, `${browser.name.toLowerCase()}-${name}.png`), Buffer.from(await this.tab.shot(), "base64"));
  }
}


async function ready(page) {
  await page.until(`document.documentElement?.dataset.ready === "yes"`, "the page starts");
  await page.reads("Recycle Bin");
}

async function desktop() {
  const page = await Page.open("/", 1280, 800, false, true);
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

  // The dungeon is behind the Welcome window from the start, and a click brings it to the front.
  await page.reads("Welcome to Visual Blood");
  await page.reads("Dungeon 3D");
  await page.shot("start");
  await page.click("Bring Dungeon 3D to the front");
  await page.reads("WASD Move   Q E Sidestep   Space Fire   F Open   M Map");
  // The first key wakes it here, because this visitor wants little motion.
  await page.tap("ArrowDown");
  await sleep(300);
  const start = await page.player();
  assert.equal(start.length, 1, "the map shows the player");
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
  const walked = await page.player();
  assert.notDeepEqual(walked, start, "a held arrow key walks");
  const picture = await page.picture();
  await sleep(300);
  assert.deepEqual(await page.player(), walked, "the walk ends with the key");
  assert.notEqual(await page.picture(), picture, "the torches burn on");
  await page.shot("dungeon");
  await page.tap("m", "KeyM");
  await sleep(150);
  assert.deepEqual(await page.player(), [], "M hides the map");
  // The orb leaves the hand when Space casts it.
  assert(await page.orb() > 20, "the orb is in the hand");
  await page.tap(" ", "Space");
  await page.until(`(${ORB}).length < 5`, "Space casts the orb");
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

/** Opens a tab of the Welcome window and presses its buttons. Each one shows what comes of it. */
async function tab(page, name, runs) {
  await page.click(name);
  for (const [button, ...words] of runs) {
    await page.click(button);
    for (const text of words) await page.until(`painted.includes(${JSON.stringify(text)})`, `${button} shows ${text}`);
  }
}

/** The window that opens first: every button of its five tabs, and its way out and back. */
async function welcome() {
  const page = await Page.open("/", 1280, 800, false, true);
  await ready(page);
  await page.reads("Welcome to Visual Blood");
  await page.reads("Classic Visual Basic, written in Blood. Zero host imports.");
  await page.click("GitHub");
  await page.click("F-Office");
  assert.deepEqual(await page.eval("window.opened"), [
    { url: "https://github.com/f-hq/visualblood", target: "_blank", features: "noopener,noreferrer" },
    { url: "https://f-office.org", target: "_blank", features: "noopener,noreferrer" },
  ]);
  await page.eval("window.opened = []");
  await page.click("Run Live Race");
  await page.reads("5.71x");
  await page.reads("9.57x");
  await page.reads("406 to 596 KB");
  await page.reads("2,118 lines, right. ");
  await page.reads("676,500, right. ");
  await page.shot("welcome-speed");
  await tab(page, "VBA Quirks", [
    ["CInt(2.5) and CInt(3.5)", "2 and 4", "MATCH"], ["CInt(True)", "-1", "MATCH"], ["Null + 1", "<Null>", "MATCH"],
    ["ByRef and (x)", "11 and 10", "MATCH"], ["2000 * 365", "Error 6", "MATCH"], [`UCase("\u00e9")`, "\u00c9", "MATCH"],
  ]);
  await page.reads("205/205 Excel");
  await page.shot("welcome-quirks");
  await tab(page, "Sandbox", [
    ["Call Windows (Declare)", "VB4001"], ["Start a program (Shell)", "VB4001"], ["Loop forever", "VB5002"], ["Fill the memory", "VB5004"],
  ]);
  await page.shot("welcome-sandbox");
  await tab(page, "X-Ray", [["Hello", "Hello, Visual Blood"], ["Banker's Round", "2 and 4"], ["Fibonacci(10)", "55"]]);
  await page.until(`painted.some((t) => /^0 errors, \\d+\\.\\d\\d ms$/.test(t))`, "the check finds no errors");
  await page.shot("welcome-xray");
  await page.click("Next >");
  await page.reads("Find the key. Leave the keep.");
  await page.shot("welcome-play");
  await page.click("Close");
  await page.until(`!painted.includes("Welcome to Visual Blood")`, "the dungeon is in front");
  await page.click("Close");
  await page.open("Visual Blood");
  await page.reads("Welcome to Visual Blood");
  await page.click("Close");
  // The icon brings it back too.
  await sleep(500);
  await page.press(await page.icon("Visual Blood"), "left", 2);
  await page.reads("Welcome to Visual Blood");
}

async function programs() {
  const page = await Page.open("/", 1280, 800, false, true);
  await ready(page);
  await page.click("Close");
  await sleep(50);
  await page.click("Close");
  await page.open("VBA Quirk Probes");
  await page.reads("12/12 MATCH");
  await page.shot("probes");
  // The table has its own colours and nothing between them, so no letter on it is smooth.
  await page.resize(1280, 800, 2);
  await page.move({ x: 700, y: 40 });
  await page.until(`document.getElementById("picture").width === 2560`, "a screen with small pixels");
  const colours = await page.eval(`(() => {
    const cells = document.getElementById("picture").getContext("2d").getImageData(${2 * 390}, ${2 * 250}, 700, 400).data;
    const seen = new Set();
    for (let i = 0; i < cells.length; i += 4) seen.add(cells.slice(i, i + 3).join());
    return [...seen].sort();
  })()`);
  assert.deepEqual(colours, ["0,0,0", "11,107,39", "216,208,209", "255,255,255"], "only black, green, the lines and white");
  await page.shot("probes-sharp");
  await page.resize(1280, 800, 1);

  await page.open("vbgrep 98");
  await page.reads(`2,118 of 41,600 lines contain "ERROR"`);
  await page.click("NEEDLE_A");
  await page.reads(`42 of 41,600 lines contain "NEEDLE_A"`);
  // The focus puts the caret at the end, so the selection comes after it.
  await page.eval(`document.querySelector("#access input").focus()`);
  await sleep(50);
  await page.eval(`document.querySelector("#access input").select()`);
  await page.type("svc-17");
  await page.tap("Enter");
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
  await page.tap("Enter");
  await page.until(`document.activeElement.tagName === "INPUT" && document.activeElement.value === ""`, "Enter makes a new line");
  await page.type("Debug.Print 6 * 7");
  await page.click("Run");
  await page.until(`painted.includes("42")`, "the typed line runs");
  await page.shot("scratchpad");
  // A line that is longer than the window follows the caret to its end and back.
  const long = `' ${"0123456789 ".repeat(20)}`;
  await page.eval(`document.querySelector("#access input").focus()`);
  await sleep(50);
  await page.type(long);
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
  const page = await Page.open("/", 1280, 800, false);
  await ready(page);
  await page.click("Run Live Race");
  await page.reads("2,118 lines, right. ");
  await page.reads("676,500, right. ");
  assert(await page.eval("document.querySelectorAll('#access button').length") > 5, "desktop stays painted after Run Live Race");
  await page.click("Close");
  await sleep(50);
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

  await page.drag(home, 560, -130);
  const away = await page.icon("vbgrep 98");
  assert.deepEqual([away.x - home.x, away.y - home.y], [560, -130], "the icon goes along");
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
  await page.reads("github.com/f-hq/visualblood");
  await page.reads("f-office.org");
  await page.click("GitHub");
  await page.click("F-Office");
  assert.deepEqual(await page.eval("window.opened"), [
    { url: "https://github.com/f-hq/visualblood", target: "_blank", features: "noopener,noreferrer" },
    { url: "https://f-office.org", target: "_blank", features: "noopener,noreferrer" },
  ]);
  await page.eval("window.opened = []");
  await page.open("GitHub");
  await page.open("F-Office");
  assert.deepEqual(await page.eval("window.opened"), [
    { url: "https://github.com/f-hq/visualblood", target: "_blank", features: "noopener,noreferrer" },
    { url: "https://f-office.org", target: "_blank", features: "noopener,noreferrer" },
  ]);
  await page.eval("window.opened = []");
  await page.click("Close");
  await sleep(100);
  await page.press(await page.icon("F-Office"), "left", 2);
  assert.deepEqual(await page.eval("window.opened"), [
    { url: "https://f-office.org", target: "_blank", features: "noopener,noreferrer" },
  ]);
  await page.press(bare, "right");
  await page.click("About Visual Blood 98");
  await page.reads("Packed with gzip");
  await page.shot("about");

  // The desktop follows the size of the browser window.
  await page.resize(1000, 640, 1.5);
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
  const page = await Page.open("/", 390, 844, true, true);
  await ready(page);
  assert.equal(await page.eval("document.documentElement.scrollWidth"), 390);
  await page.click("Run Live Race");
  await page.reads("676,500, right. ");
  await page.click("GitHub");
  await page.click("F-Office");
  assert.deepEqual(await page.eval("window.opened"), [
    { url: "https://github.com/f-hq/visualblood", target: "_blank", features: "noopener,noreferrer" },
    { url: "https://f-office.org", target: "_blank", features: "noopener,noreferrer" },
  ]);
  await page.eval("window.opened = []");
  await page.shot("phone-welcome-speed");
  await tab(page, "Quirks", [["CInt(True)", "MATCH"]]);
  await page.shot("phone-welcome-quirks");
  await tab(page, "Sandbox", [["Loop forever", "VB5002"]]);
  await page.shot("phone-welcome-sandbox");
  await tab(page, "X-Ray", [["Fibonacci(10)", "55"]]);
  await page.shot("phone-welcome-xray");
  await page.click("Play");
  await page.shot("phone-welcome-play");
  await page.click("Close");
  await page.click("Dungeon 3D");
  await page.reads("VBA frame ");
  const start = await page.picture();
  await page.click("Up");
  await sleep(500);
  assert.notEqual(await page.picture(), start, "a tap on Up walks");
  // A finger that stays on Up walks on and is no right click.
  const up = await page.place("Up");
  await page.touch(up);
  await sleep(700);
  const early = await page.picture();
  await sleep(300);
  assert.notEqual(await page.picture(), early, "a held button walks on");
  await page.touch(null);
  await page.shot("phone-dungeon");
  await page.click("Close");
  await page.shot("phone-desk");

  // Single tap on F-Office opens https://f-office.org on phone.
  await page.click("F-Office");
  assert.deepEqual(await page.eval("window.opened"), [
    { url: "https://f-office.org", target: "_blank", features: "noopener,noreferrer" },
  ]);
  await page.eval("window.opened = []");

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
  await page.touch(cell);
  await page.until(`!!document.querySelector('[aria-label="Row 9, column 1: flag"]')`, "a long touch sets a flag");
  await page.touch(null);
  await page.click("Row 8, column 8: covered");
  await page.until(`!!document.querySelector('[aria-label^="Row 8, column 8: open"]')`, "a cell opens");
  await page.shot("phone-mines");
  await page.click("Close");

  await page.click("VBA Quirk Probes");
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

/** Plays everything in one browser. Returns whether it went well. */
async function play(open, inTurns) {
  let bell;
  try {
    browser = await open();
    const late = new Promise((_, failed) => { bell = setTimeout(() => failed(Error("the check took more than 90 seconds")), 90_000); });
    const parts = [desktop, welcome, programs, mouse, phone];
    // Only the page in front gets frames and keys in Firefox.
    const all = inTurns ? (async () => { for (const part of parts) await part(); })() : Promise.all(parts.map((part) => part()));
    await Promise.race([late, all]);
    assert.deepEqual(browser.problems, [], "the console stays empty");
    console.log(`Browser check in ${browser.version}: PASS (games, the Welcome window, programs, mouse and phone, no console errors)`);
    return true;
  } catch (error) {
    console.error(error, browser?.problems ?? []);
    return false;
  } finally {
    clearTimeout(bell);
    await browser?.close();
    browser = undefined;
  }
}

const hasFirefox = spawnSync(process.env.FIREFOX ?? "firefox", ["--version"]).status === 0;
let isGood = true;
if (!options.includes("--firefox")) isGood = await play(openChrome, false);
if (options.includes("--firefox") || (!options.includes("--chrome") && hasFirefox)) isGood = (await play(openFirefox, true)) && isGood;
else if (!hasFirefox) console.log("Browser check in Firefox: left out, because this machine has none");
server.close();
if (!isGood) process.exitCode = 1;
