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

const [FORWARD, BACK, TURN_LEFT, TURN_RIGHT, STEP_RIGHT, MAP, FIRE, USE, DEMO] = [1, 2, 4, 8, 32, 64, 128, 256, 512];
const SIZE = 24;
const keep = [...dungeon.matchAll(/MapRow = "([^"]{24})"/g)].map((m) => m[1]);
const cells = keep.join("");
const doorCells = [...cells].flatMap((c, i) => ("-|X".includes(c) ? [i] : []));
const foeCells = [...cells].flatMap((c, i) => ("sh".includes(c) ? [i] : []));

/** The numbers of a state by their names. */
function look(state) {
  const n = state.split(" ").map(Number);
  const [x, y, angle, map, health, key, tick, , hurt, recoil, ended, awake, boltX, boltY, , boltLife] = n;
  const foesAt = 17 + doorCells.length;
  const foes = foeCells.map((_, i) => {
    const [life, fx, fy, mood, rest, pain] = n.slice(foesAt + i * 6, foesAt + i * 6 + 6);
    return { life, x: fx, y: fy, mood, rest, pain };
  });
  return { x, y, angle, map, health, key, tick, hurt, recoil, ended, awake, boltX, boltY, boltLife, doors: n.slice(17, foesAt), foes, things: n.slice(foesAt + foes.length * 6) };
}

/** A state with other numbers in some places. */
function change(state, changes) {
  const n = state.split(" ");
  for (const [at, value] of Object.entries(changes)) n[at] = String(value);
  return n.join(" ");
}

const stand = (state, column, row, angle) => change(state, { 0: column * 1024 + 512, 1: row * 1024 + 512, 2: angle });
const foeField = (i, field) => 17 + doorCells.length + i * 6 + field;
const play = (state, keys, times = 1) => {
  let view;
  for (let i = 0; i < times; i++) view = frame(dungeon, view?.state ?? state, keys, 0);
  return view;
};
/** The part of the picture without the map, the hand and the status strip. */
const room = ({ grid }) => grid.rows.slice(0, 60).map((row) => row.slice(0, 128)).join("\n");

test("the keep is a closed place with one key, one gate and foes", () => {
  assert.equal(keep.length, SIZE);
  for (let i = 0; i < SIZE; i++) for (const c of [keep[0][i], keep[SIZE - 1][i], keep[i][0], keep[i][SIZE - 1]]) assert.match(c, /[#RBTE]/);
  for (const one of "SkXE") assert.equal(cells.split(one).length, 2, one);
  assert.equal(cells[doorCells.at(-1)], "X", "the gate is the last door");
  for (const at of doorCells) {
    const [low, high] = cells[at] === "|" ? [at - SIZE, at + SIZE] : [at - 1, at + 1];
    for (const side of [low, high]) assert.match(cells[side], /[#RBGT]/, `door ${at} stands in a wall`);
  }
});

test("the dungeon draws 160 columns in sixteen colours", () => {
  const { grid, values } = frame(dungeon, "", 0, 0);
  assert.deepEqual([grid.kind, grid.width, grid.height], ["pixels", 160, 100]);
  assert.match(values.palette, /^(#[0-9a-f]{6} ?){16}$/);
  assert.match(grid.rows.join(""), /^[0-9a-f]+$/);
  assert.ok(new Set(grid.rows.join("")).size >= 14);
  const columns = new Set(Array.from({ length: 128 }, (_, x) => grid.rows.map((row) => row[x]).join("")));
  assert.ok(columns.size > 90, "columns differ");
});

test("keys turn, walk and hide the map", () => {
  const { state } = frame(dungeon, "", 0, 0);
  const { x, y, angle } = look(state);
  assert.equal(look(play(state, TURN_RIGHT).state).angle, angle + 12);
  assert.equal(look(play(state, TURN_LEFT).state).angle, (angle + 1012) % 1024);
  const walked = look(play(state, FORWARD).state);
  assert.ok(walked.x > x && walked.y === y);
  const both = look(play(state, FORWARD | BACK).state);
  assert.deepEqual([both.x, both.y], [x, y], "forward and back cancel");
  const aside = look(play(state, STEP_RIGHT).state);
  assert.ok(aside.x === x && aside.y > y);
  const noMap = play(state, MAP);
  assert.equal(look(noMap.state).map, 0);
  assert.notEqual(noMap.grid.rows[4].slice(133), frame(dungeon, state, 0, 0).grid.rows[4].slice(133));
});

test("a long random walk never enters a wall and never fails", () => {
  let { state } = frame(dungeon, "", 0, 0);
  let random = 7;
  const seen = new Set();
  for (let i = 0; i < 1500; i++) {
    if (i % 12 === 0) random = (random * 1103515245 + 12345) % 2147483648;
    // Nobody dies on this walk.
    state = change(play(state, (random >> 8) & 63).state, { 4: 100 });
    const { x, y, doors, foes } = look(state);
    for (const [ax, ay] of [[x, y], ...foes.filter((f) => f.life > 0).map((f) => [f.x, f.y])]) {
      const at = (ay >> 10) * SIZE + (ax >> 10);
      const door = doorCells.indexOf(at);
      assert.ok(door >= 0 ? doors[door] >= 800 : ".Sskhcv".includes(cells[at]), `${cells[at]} at ${ax >> 10}, ${ay >> 10}`);
    }
    seen.add(`${x >> 10},${y >> 10}`);
  }
  assert.ok(seen.size > 12, `only ${seen.size} cells`);
});

test("a door opens for a walker and for F, stays open for somebody in it, and closes", () => {
  const { state } = frame(dungeon, "", 0, 0);
  const door = doorCells.indexOf(3 * SIZE + 6);
  const before = stand(state, 5, 3, 0);
  for (const keys of [FORWARD, USE]) {
    const open = play(play(before, keys, keys === FORWARD ? 4 : 1).state, 0, 12);
    assert.ok(look(open.state).doors[door] >= 1024);
    assert.notEqual(room(open), room(play(before, 0)), "the picture shows it");
  }
  const inside = play(change(stand(state, 6, 3, 0), { [17 + door]: 1024 }), 0, 200);
  assert.ok(look(inside.state).doors[door] >= 1024);
  const away = play(change(stand(state, 2, 3, 0), { [17 + door]: 1024, [foeField(0, 0)]: 0 }), 0, 200);
  assert.equal(look(away.state).doors[door], 0);
});

test("the gate needs the key, and behind it is the dawn", () => {
  const { state } = frame(dungeon, "", 0, 0);
  const gate = doorCells.length - 1;
  const before = change(stand(state, 10, 21, 256), Object.fromEntries(foeCells.map((_, i) => [foeField(i, 0), 0])));
  const shut = play(before, FORWARD, 6);
  assert.match(shut.values.hint, /locked/);
  assert.equal(look(shut.state).doors[gate], 0);
  let view = { state: change(before, { 5: 1 }) };
  const boxes = [];
  for (let i = 0; i < 60; i++) {
    view = play(view.state, FORWARD);
    if (view.values.msgbox) boxes.push(view.values.msgbox);
  }
  assert.equal(boxes.length, 1);
  assert.match(boxes[0], /^info\|You see the dawn again, with 0 of 5 chalices/);
});

test("a bolt hurts and slays a foe in aim, and a wall stops it", () => {
  const { state } = frame(dungeon, "", 0, 0);
  // The first skull stands three cells to the east in an empty hall.
  const others = Object.fromEntries(foeCells.slice(1).map((_, i) => [foeField(i + 1, 0), 0]));
  const x = 11 * 1024 + 512, y = 7 * 1024 + 512;
  const start = change(stand(state, 8, 7, 0), { ...others, [foeField(0, 0)]: 2, [foeField(0, 1)]: x, [foeField(0, 2)]: y, [foeField(0, 3)]: 0 });
  let view = play(start, FIRE);
  assert.ok(look(view.state).boltLife > 0 && look(view.state).recoil > 0);
  view = play(view.state, 0, 12);
  const hit = look(view.state).foes[0];
  assert.deepEqual([hit.life, hit.mood], [1, 4], "it is hurt and hunts");
  for (let i = 0; i < 60 && look(view.state).foes[0].life > 0; i++) view = play(view.state, i % 15 === 0 ? FIRE : 0);
  assert.equal(look(view.state).foes[0].life, 0);
  assert.ok(look(view.state).foes[0].rest > 0, "it dissolves");
  assert.equal(look(play(view.state, 0, 20).state).foes[0].rest, 0);
  // Aimed at a wall, the bolt is gone after a moment, and nobody was hurt.
  const missed = play(play(change(start, { 2: 512 }), FIRE).state, 0, 20);
  assert.deepEqual([look(missed.state).boltLife, look(missed.state).foes[0].life], [0, 2]);
});

test("things hide behind walls", () => {
  const { state } = frame(dungeon, "", 0, 0);
  const gone = Object.fromEntries(foeCells.map((_, i) => [foeField(i, 0), 0]));
  const here = change(stand(state, 2, 3, 0), gone);
  const empty = room(play(here, DEMO));
  const put = (column) => room(play(change(here, { [foeField(0, 0)]: 2, [foeField(0, 1)]: column * 1024 + 512, [foeField(0, 2)]: 3 * 1024 + 512 }), DEMO));
  assert.notEqual(put(5), empty, "in this room");
  assert.equal(put(9), empty, "behind the shut door");
});

test("the key, the chalices and the vials can be taken", () => {
  const { state } = frame(dungeon, "", 0, 0);
  const at = (mark) => { const i = cells.indexOf(mark); return [i % SIZE, Math.floor(i / SIZE)]; };
  const nobody = change(state, Object.fromEntries(foeCells.map((_, i) => [foeField(i, 0), 0])));
  assert.equal(look(play(stand(nobody, ...at("k"), 0), 0).state).key, 1);
  const left = (s) => look(s).things.filter((n) => n === 1).length;
  assert.equal(left(play(stand(nobody, ...at("c"), 0), 0).state), left(state) - 1);
  const healed = play(change(stand(nobody, ...at("v"), 0), { 4: 40 }), 0);
  assert.equal(look(healed.state).health, 75);
  assert.equal(left(play(stand(nobody, ...at("v"), 0), 0).state), left(state), "a healthy player leaves the vial");
});

test("a keep in the background moves, and nobody is hurt in it", () => {
  let view = frame(dungeon, "", DEMO, 0);
  const first = room(view);
  // A skull right beside the player.
  let state = change(view.state, { [foeField(0, 1)]: 2 * 1024 + 512, [foeField(0, 2)]: 2 * 1024 });
  view = play(state, DEMO, 60);
  assert.notEqual(room(view), first);
  assert.deepEqual([look(view.state).health, look(view.state).awake], [100, 0]);
  // After the first key the player stays as they are.
  state = play(state, TURN_RIGHT).state;
  assert.equal(look(play(state, DEMO, 20).state).angle, look(state).angle);
  assert.equal(look(play(state, DEMO, 20).state).health, look(state).health);
});

test("the foes end the game of somebody who does nothing", () => {
  const { state } = frame(dungeon, "", 0, 0);
  let view = { state: change(play(state, TURN_RIGHT).state, { [foeField(0, 1)]: 3 * 1024 + 512, [foeField(0, 2)]: 2 * 1024 + 512 }) };
  const boxes = [];
  let wasRed = false;
  for (let i = 0; i < 1200 && look(view.state).ended === 0; i++) {
    view = play(view.state, 0);
    wasRed ||= view.values.palette.startsWith("#2a0206");
    if (view.values.msgbox) boxes.push(view.values.msgbox);
  }
  assert.ok(wasRed, "a bite turns the picture red");
  assert.deepEqual([look(view.state).health, look(view.state).ended, boxes.length], [0, 2, 1]);
  assert.match(boxes[0], /^critical\|The keep has claimed you\. 0 foes fell first\.$/);
  assert.equal(play(view.state, FORWARD).values.msgbox, undefined, "the box shows once");
});

/** The next cell on the shortest way through floors and doors. */
function next(from, goal) {
  const before = new Map([[goal, goal]]);
  for (const at of before.keys()) {
    if (at === from) return before.get(at);
    for (const step of [1, -1, SIZE, -SIZE]) {
      if (!before.has(at + step) && /[.SskhcvX|E-]/.test(cells[at + step] ?? "#")) before.set(at + step, at);
    }
  }
  throw Error(`no way from ${from} to ${goal}`);
}

test("somebody who walks to the key and then to the gate can win", (t) => {
  let view = frame(dungeon, "", 0, 0);
  let steps = 0;
  for (; steps < 6000 && !view.values.msgbox; steps++) {
    const me = look(view.state);
    const here = (me.y >> 10) * SIZE + (me.x >> 10);
    const turnTo = (x, y) => {
      const wanted = Math.round((Math.atan2(y - me.y, x - me.x) * 512) / Math.PI);
      return ((wanted - me.angle + 512 + 2048) % 1024) - 512;
    };
    const near = me.foes.filter((f) => f.life > 0 && f.mood === 4)
      .map((f) => ({ ...f, far: Math.hypot(f.x - me.x, f.y - me.y) })).sort((a, b) => a.far - b.far)[0];
    let keys = 0, turn;
    if (near && near.far < 5000) {
      turn = turnTo(near.x, near.y);
      if (Math.abs(turn) < 28) keys |= FIRE;
      if (near.far < 1800) keys |= BACK;
    } else {
      const goal = cells.indexOf(me.key ? "E" : "k");
      const to = next(here, goal);
      turn = turnTo((to % SIZE) * 1024 + 512, Math.floor(to / SIZE) * 1024 + 512);
      if (Math.abs(turn) < 48) keys |= FORWARD;
    }
    if (turn > 8) keys |= TURN_RIGHT;
    if (turn < -8) keys |= TURN_LEFT;
    view = play(view.state, keys);
  }
  const end = look(view.state);
  assert.match(view.values.msgbox ?? "nothing", /^info\|You see the dawn again/);
  t.diagnostic(`out after ${Math.round(steps / 30)} s with ${end.health} health and ${end.foes.filter((f) => f.life <= 0).length} of ${end.foes.length} foes slain`);
});

test("dungeon frames are fast", (t) => {
  let { state } = frame(dungeon, "", 0, 0);
  timed(t, "raycaster3d.bas", dungeon, 12, (call) => ({ state } = call(state, FORWARD | TURN_RIGHT | FIRE, 0)));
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
