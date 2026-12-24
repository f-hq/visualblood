// Drives a headless browser for test_page.mjs, with real pointer, touch and key events. Chrome speaks
// its DevTools protocol and Firefox speaks WebDriver BiDi. Both give the same few functions:
//
//   browser: name, version, page(options), problems, close()
//   page:    goto(url), eval(expression), resize(w, h, sharpness), move(at), down(at, button, count),
//            up(at, button, count), touch(at or null), key(type, key, code), type(text), shot()
import { spawn } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { homedir, tmpdir } from "node:os";
import { join } from "node:path";

/** Starts a program and waits for the address that it prints. */
async function launch(command, args, address) {
  const child = spawn(command, args, { stdio: ["ignore", "ignore", "pipe"] });
  const endpoint = await new Promise((done, failed) => {
    let text = "";
    child.on("error", failed);
    child.on("exit", () => failed(Error(`${command} did not start.\n${text}`)));
    child.stderr.on("data", (part) => {
      text += part;
      const found = text.match(address);
      if (found) done(found[1]);
    });
  });
  child.removeAllListeners("exit");
  return { child, endpoint };
}

/** A socket whose messages have a number and an answer. Everything else goes to `heard`. */
async function connect(endpoint, heard) {
  const socket = new WebSocket(endpoint);
  await new Promise((done, failed) => {
    socket.addEventListener("open", done);
    socket.addEventListener("error", () => failed(Error(`no connection to ${endpoint}`)));
  });
  let serial = 0;
  const waiting = new Map();
  socket.addEventListener("message", ({ data }) => {
    const m = JSON.parse(data);
    if (!m.id) return heard(m);
    const { done, failed, method } = waiting.get(m.id);
    waiting.delete(m.id);
    if (m.error) failed(Error(`${method}: ${m.error.message ?? `${m.error} ${m.message}`}`));
    else done(m.result);
  });
  const call = (method, params = {}, more = {}) => {
    const id = ++serial;
    socket.send(JSON.stringify({ id, method, params, ...more }));
    return new Promise((done, failed) => waiting.set(id, { done, failed, method }));
  };
  return { call, socket };
}

async function end(child, socket, profile, close) {
  await close().catch(() => {});
  if (child.exitCode === null && child.signalCode === null) await new Promise((done) => child.once("exit", done));
  socket.close();
  rmSync(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
}

// ---- Chrome ----

const KEY_NUMBERS = { Enter: 13, Escape: 27, End: 35, ArrowUp: 38, ArrowRight: 39, ArrowDown: 40, ArrowLeft: 37, Backspace: 8 };

export async function openChrome() {
  const profile = mkdtempSync(join(tmpdir(), "vb98-chrome-"));
  const { child, endpoint } = await launch(process.env.CHROME ?? "google-chrome", [
    "--headless=new", "--remote-debugging-port=0", `--user-data-dir=${profile}`, "--no-first-run", "--disable-extensions", "about:blank",
  ], /listening on (ws:\S+)/);
  const problems = [];
  const { call, socket } = await connect(endpoint, ({ method, params }) => {
    if (method === "Runtime.exceptionThrown") problems.push(params.exceptionDetails.exception?.description ?? params.exceptionDetails.text);
    if (method === "Runtime.consoleAPICalled" && ["error", "warning"].includes(params.type)) problems.push(params.args.map((a) => a.value ?? a.description).join(" "));
    if (method === "Log.entryAdded" && ["error", "warning"].includes(params.entry.level)) problems.push(`${params.entry.text} ${params.entry.url ?? ""}`);
  });

  async function page({ width, height, isPhone, isStill, before }) {
    const { targetId } = await call("Target.createTarget", { url: "about:blank", newWindow: true });
    const { sessionId } = await call("Target.attachToTarget", { targetId, flatten: true });
    const to = (method, params) => call(method, params, { sessionId });
    const resize = (w, h, sharpness) => to("Emulation.setDeviceMetricsOverride", { width: w, height: h, deviceScaleFactor: sharpness, mobile: isPhone });
    for (const domain of ["Page", "Runtime", "Log"]) await to(`${domain}.enable`);
    await resize(width, height, isPhone ? 3 : 1);
    // Without this, only one of the pages would get animation frames and keyboard focus.
    await to("Emulation.setFocusEmulationEnabled", { enabled: true });
    if (isPhone) await to("Emulation.setTouchEmulationEnabled", { enabled: true });
    if (isStill) await to("Emulation.setEmulatedMedia", { features: [{ name: "prefers-reduced-motion", value: "reduce" }] });
    await to("Page.addScriptToEvaluateOnNewDocument", { source: before });
    let held = null;
    const mouse = (type, at, button = "none", clickCount = 0) => {
      const buttons = held === null ? 0 : held === "right" ? 2 : 1;
      return to("Input.dispatchMouseEvent", { type, ...at, button, buttons, clickCount });
    };
    return {
      goto: (url) => to("Page.navigate", { url }),
      async eval(expression) {
        const { result, exceptionDetails } = await to("Runtime.evaluate", { expression, returnByValue: true, awaitPromise: true });
        if (exceptionDetails) throw Error(exceptionDetails.exception?.description ?? exceptionDetails.text);
        return result.value;
      },
      resize,
      move: (at) => mouse("mouseMoved", at, held ?? "none"),
      down: (at, button, count) => mouse("mousePressed", at, (held = button), count),
      up: (at, button, count) => ((held = null), mouse("mouseReleased", at, button, count)),
      touch: (at) => to("Input.dispatchTouchEvent", { type: at ? "touchStart" : "touchEnd", touchPoints: at ? [at] : [] }),
      key: (type, key, code) => to("Input.dispatchKeyEvent", { type, key, code, text: key === "Enter" && type === "keyDown" ? "\r" : undefined, windowsVirtualKeyCode: KEY_NUMBERS[key] }),
      type: (text) => to("Input.insertText", { text }),
      shot: async () => (await to("Page.captureScreenshot", { format: "png" })).data,
    };
  }

  const { product } = await call("Browser.getVersion");
  return { name: "Chrome", version: product, page, problems, close: () => end(child, socket, profile, () => call("Browser.close")) };
}

// ---- Firefox ----

const KEY_LETTERS = { Enter: "\uE006", Escape: "\uE00C", End: "\uE010", ArrowUp: "\uE013", ArrowRight: "\uE014", ArrowDown: "\uE015", ArrowLeft: "\uE012", Backspace: "\uE003" };

/** Settings that keep a new profile from talking to anybody and from opening pages of its own. */
const QUIET = {
  "app.update.auto": false, "app.normandy.enabled": false, "browser.aboutwelcome.enabled": false,
  "browser.shell.checkDefaultBrowser": false, "browser.safebrowsing.update.enabled": false,
  "datareporting.healthreport.uploadEnabled": false, "datareporting.policy.dataSubmissionEnabled": false,
  "network.captive-portal-service.enabled": false, "network.connectivity-service.enabled": false,
  "services.settings.server": "data:,", "toolkit.telemetry.enabled": false,
};

/** Firefox as a snap may only use its own folder. */
function profileFolder() {
  const own = join(homedir(), "snap/firefox/common");
  return existsSync("/snap/bin/firefox") && existsSync(own) ? own : tmpdir();
}

export async function openFirefox() {
  const profile = mkdtempSync(join(profileFolder(), "vb98-firefox-"));
  mkdirSync(profile, { recursive: true });
  writeFileSync(join(profile, "user.js"), Object.entries(QUIET).map(([name, value]) => `user_pref(${JSON.stringify(name)}, ${JSON.stringify(value)});\n`).join(""));
  const { child, endpoint } = await launch(process.env.FIREFOX ?? "firefox", [
    "--headless", "--no-remote", "--remote-debugging-port", "0", "--profile", profile, "about:blank",
  ], /BiDi listening on (ws:\S+)/);
  const problems = [];
  const { call, socket } = await connect(`${endpoint}/session`, ({ method, params }) => {
    if (method === "log.entryAdded" && ["error", "warn"].includes(params.level)) problems.push(params.text);
  });
  const { capabilities } = await call("session.new", { capabilities: {} });
  await call("session.subscribe", { events: ["log.entryAdded"] });

  async function page({ width, height, isPhone, isStill, before }) {
    const { context } = await call("browsingContext.create", { type: "window" });
    const act = (type, id, actions, parameters) => call("input.performActions", { context, actions: [{ type, id, actions, parameters }] });
    const mouse = (...actions) => act("pointer", "mouse", actions, { pointerType: "mouse" });
    const to = ({ x, y }) => ({ type: "pointerMove", x: Math.round(x), y: Math.round(y) });
    const number = (button) => (button === "right" ? 2 : 0);
    const resize = (w, h, sharpness) => call("browsingContext.setViewport", { context, viewport: { width: w, height: h }, devicePixelRatio: sharpness });
    await resize(width, height, isPhone ? 3 : 1);
    // Firefox has this setting for all pages only, so the page gets the answer here.
    const still = isStill ? `{
      const { matchMedia } = window;
      window.matchMedia = (query) => (query.includes("prefers-reduced-motion") ? { matches: true } : matchMedia.call(window, query));
    }` : "";
    await call("script.addPreloadScript", { functionDeclaration: `() => { ${still} ${before} }`, contexts: [context] });
    return {
      async goto(url) {
        await call("browsingContext.activate", { context });
        await call("browsingContext.navigate", { context, url, wait: "interactive" });
      },
      async eval(expression) {
        const { result, exceptionDetails } = await call("script.evaluate", {
          expression: `(async () => JSON.stringify([await (${expression})]))()`, target: { context }, awaitPromise: true,
        });
        if (exceptionDetails) throw Error(exceptionDetails.text);
        return JSON.parse(result.value)[0] ?? undefined;
      },
      resize,
      move: (at) => mouse(to(at)),
      down: (at, button) => mouse(to(at), { type: "pointerDown", button: number(button) }),
      up: (at, button) => mouse(to(at), { type: "pointerUp", button: number(button) }),
      touch: (at) => act("pointer", "finger", at ? [to(at), { type: "pointerDown", button: 0 }] : [{ type: "pointerUp", button: 0 }], { pointerType: "touch" }),
      key: (type, key) => act("key", "keyboard", [{ type, value: KEY_LETTERS[key] ?? key }]),
      type: (text) => act("key", "keyboard", [...text].flatMap((value) => [{ type: "keyDown", value }, { type: "keyUp", value }])),
      shot: async () => (await call("browsingContext.captureScreenshot", { context })).data,
      close: () => call("browsingContext.close", { context }),
    };
  }

  return { name: "Firefox", version: `Firefox/${capabilities.browserVersion}`, page, problems, close: () => end(child, socket, profile, () => call("browser.close")) };
}
