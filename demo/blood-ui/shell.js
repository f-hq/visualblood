// Gives vb98.wasm a canvas, a clock and the visitor's input. The desktop, the games and the VBA
// engine are all inside of the module. This file knows none of them.
//
// The files in blood/ are the browser host of Blood's own ui.web package, as its release has them.
// Its `start` paints no canvas strokes and forwards no arrow keys, so this page has its own loop
// around the same parts.
import { semantics } from "./blood/host.js";
import { openWindow } from "./blood/window.js";
import { decodeHalf, drawQuads2d, labels } from "./blood/render.js";
import { CLIP, EV, NO_CLIP, STRIDE } from "./blood/abi.js";

const $ = (id) => document.getElementById(id);
const desk = $("desk"), canvas = $("picture"), facts = $("facts");
const ctx = canvas.getContext("2d", { alpha: false });

function fail(error) {
  $("error").hidden = false;
  $("error").textContent = `Visual Blood 98 stopped.\n${error?.message ?? error}`;
}

// ---- Strokes ----

const inks = new Map();

/** The CSS colour for a premultiplied linear colour in four half floats. */
function ink(low, high) {
  const key = low + high * 2 ** 32;
  let css = inks.get(key);
  if (css === undefined) {
    const alpha = Math.min(1, decodeHalf(high >>> 16));
    const byte = (half) => {
      const c = Math.min(1, Math.max(0, decodeHalf(half) / (alpha || 1)));
      return Math.round(255 * (c < 0.0031308 ? 12.92 * c : 1.055 * c ** (1 / 2.4) - 0.055));
    };
    css = `rgb(${byte(low & 0xffff)} ${byte(low >>> 16)} ${byte(high & 0xffff)} / ${alpha})`;
    if (inks.size > 4096) inks.clear();
    inks.set(key, css);
  }
  return css;
}

/** Paints the straight strokes of one layer. The desktop draws all of its pixels with them. */
function strokes(frame, scale, overlay) {
  if (!frame.strokeCount) return;
  const data = new DataView(frame.strokes.buffer, frame.strokes.byteOffset, frame.strokeCount * STRIDE.stroke);
  const clips = frame.clipCount
    ? new DataView(frame.clips.buffer, frame.clips.byteOffset, frame.clipCount * STRIDE.clip) : null;
  let current = NO_CLIP;
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.save();
  for (let i = 0; i < frame.strokeCount; i++) {
    const at = i * STRIDE.stroke;
    if (!!(data.getUint32(at + 56, true) & 4) !== overlay || data.getUint32(at + 60, true) !== 0) continue;
    const clip = data.getUint32(at + 48, true);
    if (clip !== current) {
      ctx.restore();
      ctx.save();
      current = clip;
      if (clip !== NO_CLIP && clips && clip < frame.clipCount) {
        const c = clip * STRIDE.clip + CLIP.rect;
        const edge = (o) => clips.getFloat32(c + o, true) * scale;
        ctx.beginPath();
        ctx.rect(edge(0), edge(4), edge(8), edge(12));
        ctx.clip();
      }
    }
    const x0 = data.getFloat32(at, true), y0 = data.getFloat32(at + 4, true);
    const x1 = data.getFloat32(at + 16, true), y1 = data.getFloat32(at + 20, true);
    const half = data.getFloat32(at + 24, true);
    const flat = Math.abs(y1 - y0) < 0.001;
    // Edges go to whole device pixels, so that neighbours touch without a seam.
    const left = Math.round((flat ? Math.min(x0, x1) : x0 - half) * scale);
    const right = Math.round((flat ? Math.max(x0, x1) : x0 + half) * scale);
    const top = Math.round((flat ? y0 - half : Math.min(y0, y1)) * scale);
    const bottom = Math.round((flat ? y0 + half : Math.max(y0, y1)) * scale);
    ctx.fillStyle = ink(data.getUint32(at + 40, true), data.getUint32(at + 44, true));
    ctx.fillRect(left, top, right - left, bottom - top);
  }
  ctx.restore();
}

// ---- The loop ----

let ui, sync, last;
let width = 0, height = 0, scale = 1;
let raf = 0, timer = 0;
let byPointer = false;
let moduleSize = "";
const times = [];

function paint(frame) {
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.fillStyle = "#0b0305";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  for (const layer of ["base", "overlay"]) {
    drawQuads2d(ctx, frame, width, height, scale, layer, false);
    strokes(frame, scale, layer === "overlay");
    labels(ctx, frame.runs, width, height, scale, layer, false);
  }
}

/** An event of this module alone: make the next VBA call that waits, and draw nothing. */
const EV_WORK = 98;

/**
 * Sends one event and makes the VBA calls that it led to. The module imports nothing, so it has no
 * clock. Each call is therefore a step of its own, and the next step tells the module how long it
 * took. The games show these times.
 */
function step(kind, mods, a, b) {
  const frame = ui.step(performance.now(), kind, mods, a, b);
  let micros = 0;
  for (let calls = 0; ; calls++) {
    const start = performance.now();
    const { selection } = ui.step(start, EV_WORK, 0, micros);
    if (selection[0] === 0) return calls === 0 ? frame : ui.step(performance.now());
    micros = Math.round((performance.now() - start) * 1000);
  }
}

/** Sends one event, or only the time, and paints what the module answers. */
function send(kind = 0, mods = 0, a = 0, b = 0) {
  if (!ui || ui.dead) return null;
  cancelAnimationFrame(raf);
  clearTimeout(timer);
  let frame;
  try {
    if (kind === EV.key) byPointer = false;
    const start = performance.now();
    frame = step(kind, mods, a, b);
    times.push(performance.now() - start);
    frame.pointerFocus = byPointer;
    last = frame;
    paint(frame);
    // This can send another event. That one has then planned the next step.
    sync(frame, kind === EV.down);
  } catch (error) {
    fail(error);
    return null;
  }
  if (last !== frame) return last;
  if (frame.wakeup.kind === "now") {
    raf = requestAnimationFrame(() => send());
  } else if (frame.wakeup.kind === "at") {
    timer = setTimeout(() => send(), Math.min(Math.max(0, Math.ceil(frame.wakeup.deadline - performance.now())), 2 ** 31 - 1));
  }
  return frame;
}

function edit(id, op, anchor, caret, text, basis) {
  try {
    const ok = ui.edit(performance.now(), id, op, anchor, caret, text, basis);
    send();
    return ok;
  } catch (error) {
    fail(error);
    return false;
  }
}

function resize() {
  const w = desk.clientWidth, h = desk.clientHeight, s = Math.min(devicePixelRatio || 1, 3);
  if (!w || !h || (w === width && h === height && s === scale)) return;
  [width, height, scale] = [w, h, s];
  canvas.width = Math.round(w * s);
  canvas.height = Math.round(h * s);
  send(EV.resize, 0, w * 16, h * 16);
}

// ---- Keyboard ----

const ARROWS = { ArrowUp: 63232, ArrowDown: 63233, ArrowLeft: 63234, ArrowRight: 63235 };
/** What the module calls each direction that can be held. The release of one is a key of its own. */
const HOLDS = { ArrowUp: 1, KeyW: 1, ArrowDown: 2, KeyS: 2, ArrowLeft: 4, KeyA: 4, ArrowRight: 8, KeyD: 8, KeyQ: 16, KeyE: 32 };
const RELEASED = 0xe000;
const held = new Set();

function release(code) {
  if (held.delete(code)) send(EV.key, 0, RELEASED + HOLDS[code]);
}

// This runs before the handlers of the host, which know no arrow keys and no release.
window.addEventListener("keydown", (e) => {
  if (e.isComposing || e.metaKey || e.ctrlKey || e.altKey || e.target.closest?.("header")) return;
  const inField = e.target.tagName === "INPUT";
  const wanted = inField ? ["Enter", "ArrowUp", "ArrowDown"].includes(e.key) : e.key.length === 1 || e.key in ARROWS || e.key === "Enter" || e.key === "Escape";
  if (!wanted) return;
  e.preventDefault();
  e.stopPropagation();
  if (e.repeat && !inField) return;
  if (!inField && e.code in HOLDS) held.add(e.code);
  const code = ARROWS[e.key] ?? { Enter: 13, Escape: 27 }[e.key] ?? e.key.toLowerCase().codePointAt(0);
  send(EV.key, 0, code);
}, true);
window.addEventListener("keyup", (e) => release(e.code), true);

// ---- Pointer ----

let pointer = null, button = 0;

function point(kind, e, mods = 0) {
  const box = desk.getBoundingClientRect();
  return send(kind, mods, Math.round((e.clientX - box.left) * 16), Math.round((e.clientY - box.top) * 16));
}

desk.addEventListener("pointerdown", (e) => {
  byPointer = true;
  if (pointer !== null || !e.isPrimary || (e.button !== 0 && e.button !== 2) || e.target.tagName === "INPUT") return;
  e.preventDefault();
  pointer = e.pointerId;
  // Blood counts the right button as 1, in the bits above the keys.
  button = e.button === 2 ? 1 << 16 : 0;
  desk.setPointerCapture(pointer);
  const frame = point(EV.down, e, button);
  if (frame && !frame.focus) desk.focus({ preventScroll: true });
});
desk.addEventListener("pointermove", (e) => {
  if (e.isPrimary && e.target.tagName !== "INPUT" && (pointer === null || pointer === e.pointerId)) point(EV.move, e);
});
desk.addEventListener("pointerup", (e) => {
  if (pointer !== e.pointerId) return;
  pointer = null;
  point(EV.up, e, button);
});
const cancel = (e) => {
  if (pointer !== e.pointerId) return;
  pointer = null;
  send(EV.blur);
};
desk.addEventListener("pointercancel", cancel);
desk.addEventListener("lostpointercapture", cancel);
desk.addEventListener("pointerleave", () => { if (pointer === null) send(EV.move, 0, -16, -16); });
desk.addEventListener("contextmenu", (e) => e.preventDefault());
desk.addEventListener("wheel", (e) => {
  if (e.ctrlKey) return;
  e.preventDefault();
  const unit = [1, 24, height][e.deltaMode] * -16;
  point(EV.move, e);
  send(EV.scroll, 0, Math.round(e.deltaX * unit), Math.round(e.deltaY * unit));
}, { passive: false });

window.addEventListener("blur", () => {
  for (const code of [...held]) release(code);
  pointer = null;
  send(EV.blur);
});

// ---- Start ----

function report() {
  if (!times.length) return;
  const mean = times.reduce((sum, t) => sum + t, 0) / times.length;
  times.length = 0;
  facts.textContent = `${moduleSize}, 0 imports. ${mean.toFixed(1)} ms a frame`;
}

try {
  const response = await fetch("vb98.wasm");
  if (!response.ok) throw Error(`vb98.wasm: HTTP ${response.status}`);
  const bytes = await response.arrayBuffer();
  moduleSize = `${(bytes.byteLength / 1e6).toFixed(2)} MB`;
  // This refuses a module that imports anything.
  ui = await openWindow(bytes, desk.clientWidth, desk.clientHeight, matchMedia("(prefers-reduced-motion: reduce)").matches);
  sync = semantics($("access"), $("access-overlay"), send, edit, () => byPointer);
  resize();
  new ResizeObserver(resize).observe(desk);
  window.addEventListener("resize", resize);
  report();
  setInterval(report, 1000);
  document.documentElement.dataset.ready = "yes";
} catch (error) {
  fail(error);
}
