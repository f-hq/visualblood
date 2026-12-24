// Plays the desktop's games in Node: node demo/web/test_games.mjs [target/visualblood.wasm]
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { VisualBlood } from "../../bindings/wasm/visualblood.mjs";
import { LOG_LINES, serverLog } from "./log.mjs";
import { ENTRY, parseFrame } from "./protocol.mjs";

const root = new URL("../../", import.meta.url);
const vb = await VisualBlood.create(readFileSync(process.argv[2] ?? new URL("target/visualblood.wasm", root)));
const read = (file) => readFileSync(new URL(`demo/web/examples/${file}`, root), "utf8");
const snake = read("snake.bas");
const mines = read("minesweeper.bas");
const dungeon = read("raycaster3d.bas");

const [LEFT, UP, RIGHT, DOWN, SPACE] = [37, 38, 39, 40, 32];
const [OPEN, FLAG, SECOND, NEW] = [1, 2, 3, 4];

const BUDGET = { maxInstructions: 20_000_000 };
const sessions = new Map();

function open(source) {
  const { session, diagnostics } = vb.openSession(source, BUDGET);
  assert.ok(session, diagnostics);
  return session;
}

/** Runs one frame exactly as the desktop does: each source is compiled once. */
function frame(source, state, ...args) {
  if (!sessions.has(source)) sessions.set(source, open(source));
  return playFrame(sessions.get(source), state, ...args);
}

function playFrame(session, state, ...args) {
  const result = session.call(ENTRY, state, ...args);
  assert.equal(result.status, 0, result.diagnostics);
  return parseFrame(result.output);
}

function median(play) {
  const times = Array.from({ length: 101 }, (_, i) => {
    const start = performance.now();
    play(i);
    return performance.now() - start;
  }).sort((a, b) => a - b);
  return times[50];
}

/** `play(frame, i)` plays one frame. This measures it with a kept session and with a new compile each time. */
function timed(t, name, source, limit, play) {
  const kept = open(source);
  const once = median((i) => play((...args) => playFrame(kept, ...args), i));
  kept.close();
  const each = median((i) => play((...args) => {
    const session = open(source);
    try {
      return playFrame(session, ...args);
    } finally {
      session.close();
    }
  }, i));
  t.diagnostic(`${name}: median ${once.toFixed(3)} ms a frame, ${each.toFixed(3)} ms with a compile in each frame`);
  assert.ok(once < limit, `${name} must be playable`);
}

/** Column and row of the first tile that `match` accepts. */
function find({ grid }, match) {
  for (let y = 0; y < grid.height; y++) {
    for (let x = 0; x < grid.width; x++) if (match.includes(grid.rows[y][x])) return [x, y];
  }
  return null;
}

test("a result that breaks the protocol is refused", () => {
  assert.throws(() => parseFrame("no marker"), /---/);
  assert.throws(() => parseFrame("s\n---\nTILES 2 2\nab\n"), /TILES 2 2/);
});

// ---- Snake ----

/** A key that brings the head closer to the apple without turning back. */
function hunt(view) {
  const [hx, hy] = find(view, "<^>v");
  const [ax, ay] = find(view, "*");
  const facing = { "<": LEFT, "^": UP, ">": RIGHT, v: DOWN }[view.grid.rows[hy][hx]];
  const wanted = [];
  if (ax < hx) wanted.push(LEFT);
  if (ax > hx) wanted.push(RIGHT);
  if (ay < hy) wanted.push(UP);
  if (ay > hy) wanted.push(DOWN);
  const key = wanted.find((k) => Math.abs(k - facing) !== 2);
  // The apple is right behind: step aside first.
  return key ?? (facing === LEFT || facing === RIGHT ? (hy > 7 ? UP : DOWN) : hx > 10 ? LEFT : RIGHT);
}

test("the snake waits, moves, and cannot turn back", () => {
  let view = frame(snake, "", 0, 1234);
  assert.ok(view.values.hint);
  const start = find(view, "<^>v");
  assert.deepEqual(find(frame(snake, view.state, 0, 0), "<^>v"), start, "no key, no move");
  view = frame(snake, view.state, RIGHT, 0);
  assert.deepEqual(find(view, "<^>v"), [start[0] + 1, start[1]]);
  view = frame(snake, view.state, LEFT, 0);
  assert.deepEqual(find(view, "<^>v"), [start[0] + 2, start[1]]);
  view = frame(snake, view.state, DOWN, 0);
  assert.deepEqual(find(view, "<^>v"), [start[0] + 2, start[1] + 1]);
});

test("the snake eats, grows and gets faster", () => {
  let view = frame(snake, "", 0, 1234);
  const parts = () => view.grid.rows.join("").replaceAll(/[.*]/g, "").length;
  assert.equal(parts(), 4);
  for (let i = 0; i < 400 && Number(view.values.score) < 5; i++) {
    view = frame(snake, view.state, hunt(view), 0);
    assert.equal(view.values.msgbox, undefined, view.values.msgbox);
    assert.ok(find(view, "*"), "there is always an apple");
  }
  assert.equal(view.values.score, "5");
  assert.equal(parts(), 9);
  assert.equal(view.values.speed, "135");
});

test("a wall and the snake itself both end the game, and the best score stays", () => {
  let view = frame(snake, "", 0, 1234);
  for (let i = 0; i < 20 && view.values.msgbox === undefined; i++) view = frame(snake, view.state, RIGHT, 0);
  assert.match(view.values.msgbox, /^critical\|You left the worksheet\. Score: 1\.$/);
  assert.ok(find(view, "X"));
  const over = view.state;
  assert.equal(frame(snake, over, UP, 0).values.msgbox, undefined, "the box shows once");
  view = frame(snake, over, SPACE, 99);
  assert.equal(view.values.score, "0");
  assert.equal(view.values.best, "1");

  // A ring of eight parts closes on itself.
  const field = (n) => String(n).padStart(4, "0");
  const ring = [142, 143, 163, 183, 182, 181, 161, 141, 140];
  const state = [1, UP, 5, 0, 0, ring.length, ...ring].map(field).join("");
  view = frame(snake, state, RIGHT, 0);
  assert.match(view.values.msgbox, /Circular reference in cell D8\./);
});

test("the head may follow into the cell that the tail leaves", () => {
  const field = (n) => String(n).padStart(4, "0");
  const square = [142, 143, 163, 162];
  const view = frame(snake, [1, LEFT, 5, 0, 0, 4, ...square].map(field).join(""), DOWN, 0);
  assert.equal(view.values.msgbox, undefined);
  assert.deepEqual(find(view, "v"), [2, 8]);
});

test("snake frames are fast", (t) => {
  const { state } = frame(snake, "", 0, 1);
  timed(t, "snake.bas", snake, 20, (play) => play(state, RIGHT, 0));
});

// ---- Minesweeper ----

const cellsOf = (view) => [...view.state.slice(4)].map(Number);

test("the first click is safe, and a field has ten mines", () => {
  for (let seed = 1; seed < 40; seed++) {
    const x = seed % 9;
    const y = (seed * 5) % 9;
    const view = frame(mines, "", OPEN, x, y, seed * 191);
    assert.notEqual(view.values.status, "3");
    assert.equal(cellsOf(view).filter((c) => c & 1).length, 10);
    assert.equal(cellsOf(view)[y * 9 + x], 2);
  }
});

test("an empty cell opens its neighbours up to the numbers", () => {
  let checked = 0;
  for (let seed = 1; seed < 40; seed++) {
    const { state, grid } = frame(mines, "", OPEN, 4, 4, seed * 97);
    const mine = (x, y) => x >= 0 && x < 9 && y >= 0 && y < 9 && (Number(state[4 + y * 9 + x]) & 1);
    for (let y = 0; y < 9; y++) {
      for (let x = 0; x < 9; x++) {
        let near = 0;
        for (const dy of [-1, 0, 1]) for (const dx of [-1, 0, 1]) near += mine(x + dx, y + dy) ? 1 : 0;
        const tile = grid.rows[y][x];
        if (tile !== "#") assert.equal(tile, String(near));
        if (tile !== "0") continue;
        checked += 1;
        for (const dy of [-1, 0, 1]) {
          for (const dx of [-1, 0, 1]) assert.notEqual(grid.rows[y + dy]?.[x + dx], "#");
        }
      }
    }
  }
  assert.ok(checked > 100);
});

test("flags count, protect a cell, and come off again", () => {
  let view = frame(mines, "", FLAG, 0, 0, 0);
  assert.equal(view.values.mines, "9");
  assert.equal(view.grid.rows[0][0], "F");
  view = frame(mines, view.state, OPEN, 0, 0, 5);
  assert.equal(view.values.status, "0", "a flag cannot be opened");
  view = frame(mines, view.state, FLAG, 0, 0, 0);
  assert.equal(view.values.mines, "10");
  assert.equal(view.grid.rows[0][0], "#");
});

test("a mine loses, every other cell wins, and a new game resets", () => {
  const start = frame(mines, frame(mines, "", OPEN, 4, 4, 77).state, SECOND, 0, 0, 0);
  assert.equal(start.values.seconds, "1");
  const at = cellsOf(start).findIndex((c) => c === 1);
  const lost = frame(mines, start.state, OPEN, at % 9, Math.floor(at / 9), 0);
  assert.match(lost.values.msgbox, /^critical\|You found a mine\. .* Time: 1 s\.$/);
  assert.equal(lost.grid.rows.join("").match(/[MX]/g).length, 10);
  assert.equal(frame(mines, lost.state, OPEN, 0, 0, 0).state, lost.state, "the game is over");
  assert.equal(frame(mines, lost.state, SECOND, 0, 0, 0).values.seconds, "1", "the clock stops");

  let view = start;
  for (let i = 0; i < 81 && view.values.status === "1"; i++) {
    const next = cellsOf(view).findIndex((c) => c === 0);
    view = frame(mines, view.state, OPEN, next % 9, Math.floor(next / 9), 0);
  }
  assert.equal(view.values.status, "2");
  assert.match(view.values.msgbox, /^info\|Field cleared\. .* Time: 1 s\.$/);
  assert.equal(frame(mines, view.state, NEW, 0, 0, 0).values.status, "0");
});

test("minesweeper frames are fast", (t) => {
  timed(t, "minesweeper.bas", mines, 20, (play, i) => play("", OPEN, 4, 4, i * 131));
});

// ---- Dungeon ----

const place = (state) => [0, 1, 2, 3, 4].map((i) => Number(state.slice(i * 5, i * 5 + 5)));

test("the dungeon draws 96 columns in ten colours", () => {
  const { grid, values } = frame(dungeon, "", 0, 0);
  assert.deepEqual([grid.kind, grid.width, grid.height], ["pixels", 96, 60]);
  assert.match(values.palette, /^(#[0-9a-f]{6} ?){10}$/);
  assert.ok(new Set(grid.rows.join("")).size >= 7);
  const columns = new Set(Array.from({ length: 78 }, (_, x) => grid.rows.map((row) => row[x]).join("")));
  assert.ok(columns.size > 40, "columns differ");
});

test("keys turn, walk and hide the map", () => {
  const start = frame(dungeon, "", 0, 0);
  const [x, y, angle] = place(start.state);
  const right = frame(dungeon, start.state, 8, 0);
  assert.equal(place(right.state)[2], angle + 3);
  assert.notDeepEqual(right.grid.rows, start.grid.rows);
  assert.equal(place(frame(dungeon, start.state, 4, 0).state)[2], angle - 3);
  const walked = place(frame(dungeon, start.state, 1, 0).state);
  assert.ok(walked[0] > x && walked[1] > y);
  assert.deepEqual(place(frame(dungeon, start.state, 3, 0).state), place(start.state), "forward and back cancel");
  const noMap = frame(dungeon, start.state, 64, 0);
  assert.equal(place(noMap.state)[3], 0);
  assert.notEqual(noMap.grid.rows[1].slice(79), start.grid.rows[1].slice(79));
});

test("a long random walk never enters a wall and never fails", () => {
  const map = [...dungeon.matchAll(/MapRow = "(\d{16})"/g)].map((m) => m[1]);
  assert.equal(map.length, 16);
  let { state } = frame(dungeon, "", 0, 0);
  let random = 7;
  const seen = new Set();
  for (let i = 0; i < 1500; i++) {
    if (i % 12 === 0) random = (random * 1103515245 + 12345) % 2147483648;
    state = frame(dungeon, state, (random >> 8) & 63, 0).state;
    const [x, y] = place(state).map((n) => n >> 10);
    assert.equal(map[y][x], "0");
    seen.add(`${x},${y}`);
  }
  assert.ok(seen.size > 12, `only ${seen.size} cells`);
});

test("the way out can be reached and is found once", () => {
  // Beside the exit, facing it.
  const state = [13 * 1024 + 512, 14 * 1024 + 512, 0, 1, 0].map((n) => String(n).padStart(5, "0")).join("");
  let view = { state };
  let boxes = 0;
  for (let i = 0; i < 20; i++) {
    view = frame(dungeon, view.state, 1, 0);
    if (view.values.msgbox) boxes += 1;
  }
  assert.equal(boxes, 1);
});

test("dungeon frames are fast", (t) => {
  let { state } = frame(dungeon, "", 0, 0);
  timed(t, "raycaster3d.bas", dungeon, 33, (play) => ({ state } = play(state, 9, 0)));
});

test("the runaway macro stops at its budget", () => {
  const result = vb.run(read("infinite_loop.bas"), { maxInstructions: 1_000_000 });
  assert.equal(result.status, 5);
  assert.match(result.diagnostics, /VB5002/);
});

// ---- vbgrep ----

test("vbgrep.bas counts the lines of the log that the benchmark writes", (t) => {
  const start = performance.now();
  const text = serverLog();
  const written = performance.now() - start;
  // The digest of `generate(41600)` in bench/cases/vbgrep/gen_log.py.
  assert.equal(LOG_LINES, 41_600);
  assert.equal(createHash("sha256").update(text).digest("hex"), "4de87c69659e6d134dbb85ddf32a929ad58d1553b3f413b149719d615d9fc36c");

  const lines = text.split("\n").slice(0, -1);
  const log = new TextEncoder().encode(text);
  const session = open(readFileSync(new URL("bench/cases/vbgrep/vbgrep.bas", root), "utf8"));
  const search = (needle) => session.call("CountMatches", log, needle);
  for (const needle of ["ERROR", "NEEDLE_A", "svc-17", "level=", "2026", "mu", "timeout", "error"]) {
    const result = search(needle);
    assert.equal(result.status, 0, result.diagnostics);
    assert.equal(Number(result.output), lines.filter((line) => line.includes(needle)).length, needle);
  }
  const memory = vb.memoryBytes;
  const middle = median(() => search("ERROR"));
  assert.equal(vb.memoryBytes, memory, "a search leaves nothing behind");
  t.diagnostic(`vbgrep.bas: median ${middle.toFixed(2)} ms for 4.0 MiB, ${Math.round(log.length / 1048.576 / middle)} MiB/s; the log took ${Math.round(written)} ms`);
  session.close();
});
