// Gives vb98.wasm a canvas, a clock and the visitor's input. The desktop, the games and the VBA
// engine are all inside of the module. This file knows none of them.
//
// The files in blood/ are the browser host of Blood's own ui.web package. Its `start` paints no
// canvas strokes and forwards no arrow keys, so this page has its own loop around the same parts.
import { semantics } from "./blood/host.js";
import { openWindow } from "./blood/window.js";
import { decodeHalf, drawQuads2d } from "./blood/render.js";
import { Pen } from "./font.mjs";
import { CLIP, EV, NO_CLIP, QUAD, QUAD_OVERLAY, STRIDE } from "./blood/abi.js";

const $ = (id) => document.getElementById(id);
const desk = $("desk"), canvas = $("picture");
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

/** Offsets of the caps word of a stroke, whose bits hold the layer and the band. */
const CAPS = 56, KIND = 60;

/**
 * Paints the straight strokes of one layer from number `from` on, up to the first one of a later
 * band. Returns where the next band goes on. Blood sends the strokes in the order of their bands.
 */
function strokes(frame, data, clips, overlay, band, from) {
  let current = NO_CLIP;
  let i = from;
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.save();
  for (; i < frame.strokeCount; i++) {
    const at = i * STRIDE.stroke;
    const caps = data.getUint32(at + CAPS, true);
    if (!!(caps & 4) !== overlay || data.getUint32(at + KIND, true) !== 0) continue;
    if (((caps >>> 8) & 0xff) > band) break;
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
  return i;
}

// ---- Words ----

/** The numbers that the desktop has for its fonts, in chrome.blood. */
const BOLD_FACE = 17, CODE_FACE = 18;
const pen = new Pen();

const fontOf = ({ face, size }) => ({ size, isBold: face === BOLD_FACE, isCode: face === CODE_FACE });

/** The numbers of a colour such as `rgba(1,2,3,0.5)`, with an opacity of 0 to 255. */
const colours = new Map();
function colourOf(css) {
  let colour = colours.get(css);
  if (colour === undefined) {
    const [red, green, blue, alpha] = css.match(/[\d.e-]+/g).map(Number);
    colour = [red, green, blue, Math.round(alpha * 255)];
    if (colours.size > 4096) colours.clear();
    colours.set(css, colour);
  }
  return colour;
}

/** Breaks a text at its line ends, and between words where it is wider than `width`. */
function wrapped(text, font, width) {
  const lines = [];
  for (const part of text.split("\n")) {
    let line = "";
    for (const word of part.split(" ")) {
      const longer = line === "" ? word : `${line} ${word}`;
      if (line !== "" && pen.measure(longer, font) > width) {
        lines.push(line);
        line = word;
      } else {
        line = longer;
      }
    }
    lines.push(line);
  }
  return lines;
}

/** How far the baseline is under the middle of a line: half of a capital letter. */
const dropOf = ({ size, isCode }) => (isCode ? (size >= 20 ? 9 : 4) : size >= 16 ? Math.round(size * 0.36) : 4);

/** Clips to a rectangle of the page. An empty one at the origin means that there is no clip. */
function clipTo([x, y, w, h]) {
  if (x === 0 && y === 0 && w === 0 && h === 0) return;
  ctx.beginPath();
  ctx.rect(Math.round(x * scale), Math.round(y * scale), Math.round(w * scale), Math.round(h * scale));
  ctx.clip();
}

/** Writes the words of one band. */
function words(runs, overlay, band) {
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  for (const run of runs) {
    if (run.overlay !== overlay || run.band !== band || !(run.w > 0 && run.h > 0)) continue;
    const font = fontOf(run), colour = colourOf(run.ink);
    ctx.save();
    clipTo(run.bounds);
    // Blood gives a text of several lines as one run, in a box that has room for them.
    const isTall = run.h > run.size * 2.2 && (run.text.includes("\n") || pen.measure(run.text, font) > run.w);
    const lines = isTall ? wrapped(run.text, font, run.w) : [run.text];
    const step = Math.min(Math.round(run.size * 1.4), run.h / lines.length);
    lines.forEach((line, i) => {
      const x = run.x + (run.align * (run.w - pen.measure(line, font))) / 2;
      pen.write(ctx, line, font, colour, x, run.y + run.h / 2 + dropOf(font) + (i - (lines.length - 1) / 2) * step, scale);
    });
    ctx.restore();
  }
}

/** The font of a text field, for the page and in style.css. */
const FIELD_FONT = { size: 13, isBold: false, isCode: true };

/** Points between the edge of a field and its text, as in style.css. */
const FIELD_PAD = 4;

/** Scrolls a field so that its caret can be seen. The browser does not when the text is set again. */
let shownCaret = "";
function followCaret(field) {
  if (field !== document.activeElement) return;
  const at = field.selectionDirection === "backward" ? field.selectionStart : field.selectionEnd;
  const now = `${at} ${field.value}`;
  if (now === shownCaret) return;
  shownCaret = now;
  const x = pen.measure(field.value.slice(0, at), FIELD_FONT);
  const room = field.clientWidth - 2 * FIELD_PAD - 2;
  if (x < field.scrollLeft) field.scrollLeft = x;
  else if (x > field.scrollLeft + room) field.scrollLeft = x - room;
}

/**
 * Writes the text of the fields that somebody can type in. The browser keeps the caret and the
 * selection, and its own letters are transparent, because it would smooth them.
 */
function fields() {
  for (const field of $("access").getElementsByTagName("input")) {
    const { x, y, width: w, height: h } = field.getBoundingClientRect();
    if (w <= 0 || h <= 0) continue;
    followCaret(field);
    ctx.save();
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    clipTo([x, y, w, h]);
    ctx.fillStyle = "#fff";
    ctx.fillRect(Math.round(x * scale), Math.round(y * scale), Math.round(w * scale), Math.round(h * scale));
    pen.write(ctx, field.value, FIELD_FONT, [0, 0, 0, 255], x + FIELD_PAD - field.scrollLeft, y + h / 2 + dropOf(FIELD_FONT), scale);
    ctx.restore();
  }
}

// ---- Wallpaper ----

const wallpaper = document.createElement("canvas");

/** Blood paints the wallpaper once for each size. A frame then only copies it. Without memory for it the desk stays dark. */
function paintWallpaper() {
  const { blood_alloc, blood_free, memory, paint_wallpaper } = ui.exports;
  const bytes = width * height * 4;
  const at = blood_alloc(bytes, 16) >>> 0;
  wallpaper.width = width;
  wallpaper.height = height;
  if (at === 0) return;
  paint_wallpaper(width, height, at, width * height);
  wallpaper.getContext("2d").putImageData(new ImageData(new Uint8ClampedArray(memory.buffer, at, bytes).slice(), width, height), 0, 0);
  blood_free(at, bytes);
}

// ---- Dungeon ----

const dungeon = document.createElement("canvas");
/** Offsets in an image of a frame. The band is in the flags. */
const IMAGE = { clip: 16, flags: 60 };
/** Room for the picture of a game, which has far fewer pixels. */
const MOST_PIXELS = 256 * 256;
let room = 0;

/**
 * Takes the picture of the dungeon out of the module. It is small, and the page only makes it larger.
 * The memory of the module can move here, so this comes before the frame and never while it is painted.
 */
function takePicture() {
  const { blood_alloc, memory, read_picture } = ui.exports;
  if (room === 0) room = blood_alloc(8 + MOST_PIXELS * 4, 16) >>> 0;
  if (room === 0) return;
  const count = read_picture(ui.handle, room, 2, room + 8, MOST_PIXELS);
  if (count === 0) return;
  const [w, h] = new Uint32Array(memory.buffer, room, 2);
  if (dungeon.width !== w || dungeon.height !== h) [dungeon.width, dungeon.height] = [w, h];
  dungeon.getContext("2d").putImageData(new ImageData(new Uint8ClampedArray(memory.buffer, room + 8, count * 4).slice(), w, h), 0, 0);
}

/** Paints the images of one band. The dungeon is the only one. */
function images(data, count, overlay, band) {
  for (let i = 0; i < count; i++) {
    const at = i * STRIDE.image;
    const flags = data.getUint32(at + IMAGE.flags, true);
    if (!!(flags & 4) !== overlay || ((flags >>> 8) & 0xff) !== band) continue;
    const box = (o) => [0, 4, 8, 12].map((k) => data.getFloat32(at + o + k, true));
    const [x, y, w, h] = box(0);
    const [left, top, right, bottom] = [x, y, x + w, y + h].map((n) => Math.round(n * scale));
    ctx.save();
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    clipTo(box(IMAGE.clip));
    ctx.drawImage(dungeon, left, top, right - left, bottom - top);
    ctx.restore();
  }
}

// ---- The loop ----

let ui, sync, last;
let width = 0, height = 0, scale = 1;
let raf = 0, timer = 0;
let byPointer = false;

/**
 * Paints a frame. Inside of a layer, Blood gives everything a band: boxes, strokes and words of a
 * band lie above all of the band before. This is how a window covers what is behind it.
 */
function paint(frame) {
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.imageSmoothingEnabled = false;
  ctx.drawImage(wallpaper, 0, 0, canvas.width, canvas.height);
  const quads = new DataView(frame.quads.buffer, frame.quads.byteOffset, frame.count * STRIDE.quad);
  const lines = new DataView(frame.strokes.buffer, frame.strokes.byteOffset, frame.strokeCount * STRIDE.stroke);
  const clips = frame.clipCount
    ? new DataView(frame.clips.buffer, frame.clips.byteOffset, frame.clipCount * STRIDE.clip) : null;
  const pictures = new DataView(frame.images.buffer, frame.images.byteOffset, frame.imageCount * STRIDE.image);
  const last = { base: -1, overlay: -1 };
  const note = (isOverlay, band) => {
    const layer = isOverlay ? "overlay" : "base";
    if (band > last[layer]) last[layer] = band;
  };
  for (let i = 0; i < frame.count; i++) {
    const flags = quads.getUint32(i * STRIDE.quad + QUAD.flags, true);
    note(flags & QUAD_OVERLAY, (flags >>> 8) & 0xff);
  }
  for (let i = 0; i < frame.strokeCount; i++) {
    const caps = lines.getUint32(i * STRIDE.stroke + CAPS, true);
    note(caps & 4, (caps >>> 8) & 0xff);
  }
  for (let i = 0; i < frame.imageCount; i++) {
    const flags = pictures.getUint32(i * STRIDE.image + IMAGE.flags, true);
    note(flags & 4, (flags >>> 8) & 0xff);
  }
  for (const run of frame.runs) note(run.overlay, run.band);
  for (const layer of ["base", "overlay"]) {
    let next = 0;
    for (let band = 0; band <= last[layer]; band++) {
      drawQuads2d(ctx, frame, width, height, scale, layer, false, band);
      images(pictures, frame.imageCount, layer === "overlay", band);
      next = strokes(frame, lines, clips, layer === "overlay", band, next);
      words(frame.runs, layer === "overlay", band);
    }
  }
}

// What the browser changes in a field by itself has to be written again.
for (const change of ["input", "scroll", "compositionupdate"]) $("access").addEventListener(change, () => fields(), true);
document.addEventListener("selectionchange", () => fields());

/** An event of this module alone: make the next VBA call that waits, and draw nothing. */
const EV_WORK = 98;
/** An event of this module alone: read and clear a pending external link ID. */
const EV_LINK = 95;
/** Strict allowlist for external URLs opened on behalf of the module. */
const LINKS = {
  1: "https://github.com/f-hq/visualblood",
  2: "https://f-office.org",
};

/**
 * Checks whether the last event requested an external link and opens it synchronously
 * inside the user gesture so browser popup blockers allow it.
 */
function openPendingLink() {
  const { selection } = ui.step(performance.now(), EV_LINK);
  const url = LINKS[selection[0]];
  if (url) window.open(url, "_blank", "noopener,noreferrer");
}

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
    if (selection[0] === 0) {
      if (calls === 0) return frame;
      takePicture();
      // mods = 1 asks for a full painted frame even if a background timer just became overdue during EV_WORK.
      return ui.step(performance.now(), 0, 1);
    }
    micros = Math.round((performance.now() - start) * 1000);
  }
}

/** Sends one event, or only the time, and paints what the module answers. */
function send(kind = 0, mods = 0, a = 0, b = 0) {
  if (!ui || ui.dead) return null;
  // A window that moves to a sharper screen keeps its size, so no event tells.
  if (sharpness() !== scale && width > 0) resize();
  cancelAnimationFrame(raf);
  clearTimeout(timer);
  let frame;
  try {
    if (kind === EV.key) byPointer = false;
    frame = step(kind, mods, a, b);
    openPendingLink();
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
  fields();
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

/** Pixels of the screen for a point. More than 3 would only cost time. */
const sharpness = () => Math.min(devicePixelRatio || 1, 3);

function resize() {
  const w = desk.clientWidth, h = desk.clientHeight, s = sharpness();
  if (!w || !h || (w === width && h === height && s === scale)) return;
  const isNew = w !== width || h !== height;
  [width, height, scale] = [w, h, s];
  if (isNew) paintWallpaper();
  canvas.width = Math.round(w * s);
  canvas.height = Math.round(h * s);
  send(EV.resize, 0, w * 16, h * 16);
}

// ---- Keyboard ----

const ARROWS = { ArrowUp: 63232, ArrowDown: 63233, ArrowLeft: 63234, ArrowRight: 63235 };
/** What the module calls each direction that can be held. The release of one is a key of its own. */
const HOLDS = { ArrowUp: 1, KeyW: 1, ArrowDown: 2, KeyS: 2, ArrowLeft: 4, KeyA: 4, ArrowRight: 8, KeyD: 8, KeyQ: 16, KeyE: 32, Space: 128 };
const RELEASED = 0xe000;
/** Two more keys that no keyboard has: the desktop is on the screen, and Ctrl with Enter. */
const WELCOME = 0xe100, RUN = 0xe10d;
const held = new Set();

function release(code) {
  if (held.delete(code)) send(EV.key, 0, RELEASED + HOLDS[code]);
}

// This runs before the handlers of the host, which know no arrow keys and no release.
window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
    e.preventDefault();
    e.stopPropagation();
    send(EV.key, 0, RUN);
    return;
  }
  if (e.isComposing || e.metaKey || e.ctrlKey || e.altKey) return;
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

/** An event of this module alone: may a finger that rests here be a right click? */
const EV_REST = 96;
const REST_MS = 450;
let rest = 0, restX = 0, restY = 0;

/** A finger has no right button, so a long touch without a movement is one. */
function startRest(e) {
  [restX, restY] = [e.clientX, e.clientY];
  rest = setTimeout(() => {
    if (pointer !== e.pointerId || ui.step(performance.now(), EV_REST).selection[0] === 0) return;
    pointer = null;
    send(EV.blur);
    point(EV.down, e, 1 << 16);
    point(EV.up, e, 1 << 16);
  }, REST_MS);
}

function point(kind, e, mods = 0) {
  const box = desk.getBoundingClientRect();
  return send(kind, mods, Math.round((e.clientX - box.left) * 16), Math.round((e.clientY - box.top) * 16));
}

desk.addEventListener("pointerdown", (e) => {
  byPointer = true;
  if (pointer !== null || !e.isPrimary || (e.button !== 0 && e.button !== 2) || e.target.tagName === "INPUT") return;
  e.preventDefault();
  pointer = e.pointerId;
  // Blood counts the right button as 1, in the bits above the keys. A Mac also has Ctrl and a click.
  button = e.button === 2 || e.ctrlKey ? 1 << 16 : 0;
  desk.setPointerCapture(pointer);
  if (e.pointerType === "touch") startRest(e);
  const frame = point(EV.down, e, button);
  if (frame && !frame.focus) desk.focus({ preventScroll: true });
});
desk.addEventListener("pointermove", (e) => {
  if (Math.hypot(e.clientX - restX, e.clientY - restY) > 8) clearTimeout(rest);
  if (e.isPrimary && e.target.tagName !== "INPUT" && (pointer === null || pointer === e.pointerId)) point(EV.move, e);
});
desk.addEventListener("pointerup", (e) => {
  clearTimeout(rest);
  if (pointer !== e.pointerId) return;
  pointer = null;
  point(EV.up, e, button);
});
const cancel = (e) => {
  clearTimeout(rest);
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

// ---- Facts ----

/** An event of this module alone: it tells the desktop a number that it cannot know. */
const EV_FACT = 97;
const FACT = { minute: 1, size: 2, packed: 3 };

function tell(fact, value) {
  ui.step(performance.now(), EV_FACT, fact, value);
  send();
}

function tellTime() {
  const now = new Date();
  tell(FACT.minute, now.getHours() * 60 + now.getMinutes());
  setTimeout(tellTime, 60_000 - (now.getTime() % 60_000));
}

async function tellSizes(bytes) {
  tell(FACT.size, bytes.byteLength);
  const packed = new Blob([bytes]).stream().pipeThrough(new CompressionStream("gzip"));
  tell(FACT.packed, (await new Response(packed).arrayBuffer()).byteLength);
}

// ---- Start ----

try {
  const response = await fetch("vb98.wasm");
  if (!response.ok) throw Error(`vb98.wasm: HTTP ${response.status}`);
  const bytes = await response.arrayBuffer();
  // This refuses a module that imports anything.
  ui = await openWindow(bytes, desk.clientWidth, desk.clientHeight, matchMedia("(prefers-reduced-motion: reduce)").matches);
  sync = semantics($("access"), $("access-overlay"), send, edit, () => byPointer);
  resize();
  new ResizeObserver(resize).observe(desk);
  window.addEventListener("resize", resize);
  tellTime();
  send(EV.key, 0, WELCOME);
  document.documentElement.dataset.ready = "yes";
  await tellSizes(bytes);
} catch (error) {
  fail(error);
}
