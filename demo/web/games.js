// Keyboard, mouse and paint for the games. The rules are in examples/*.bas and nowhere else.

import { isActive, msgBox } from "./desktop.js";
import { Engine, describe } from "./engine.js";
import { programs, watchSource } from "./programs.js";
import { ENTRY, parseFrame } from "./protocol.mjs";

/** A frame needs far less. This only stops an edited game that never ends. */
const FRAME_BUDGET = 20_000_000n;
const millis = new Intl.NumberFormat("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

/** Throws what a visitor should read when a call did not succeed. */
function check(result) {
  if (result.status !== 0) throw new Error(`${describe(result).text}\n\n${result.diagnostics.trim()}`.trim());
}

class Game {
  state = "";
  /** Whether the readout has frames per second. Only a game that runs without a pause has any. */
  showsRate = false;
  failed = false;
  engine = new Engine();
  /** Whether the worker holds this game's source as it is now. */
  #isOpen = false;
  /** Times of the last frames in microseconds and when they ended in milliseconds. */
  #times = [];
  #stamps = [];
  #queue = Promise.resolve();

  constructor(name, title, paint) {
    this.name = name;
    this.title = title;
    this.paint = paint;
    this.element = document.getElementById(`window-${name}`);
    this.canvas = this.element.querySelector("canvas.screen");
    this.readout = this.element.querySelector(".timing");
    this.element.querySelector(".view-source").onclick = () => {
      this.element.dispatchEvent(new CustomEvent("viewsource", { bubbles: true, detail: name }));
    };
    watchSource((changed) => {
      if (changed === name) this.reload();
    });
  }

  /** Compiles the source as it is now and starts again. */
  reload() {
    this.#isOpen = false;
    this.#times = [];
    this.#stamps = [];
    return this.restart();
  }

  /** Starts a new game with the program that is compiled already. */
  restart() {
    this.state = "";
    this.failed = false;
    return this.frame(...this.idle);
  }

  /** Runs one frame after those that are waiting. `args` follow the state. */
  frame(...args) {
    this.#queue = this.#queue.then(() => this.#frame(args));
    return this.#queue;
  }

  async #frame(args) {
    if (this.failed) return;
    // A changing number for games that need chance. VBA has Rnd; this engine does not yet.
    const clock = Math.floor(performance.now()) % 1_000_000;
    let result;
    try {
      if (!this.#isOpen) {
        // From here on a new source sets this to false again.
        this.#isOpen = true;
        const opened = await this.engine.open(programs[this.name].source, { budget: FRAME_BUDGET, deadline: 4000 });
        check(opened);
        this.readout.title = `${programs[this.name].file} compiled once, in ${millis.format(opened.elapsed / 1000)} ms`;
      }
      result = await this.engine.invoke(ENTRY, [this.state, ...args, clock], { deadline: 4000 });
      check(result);
      const { state, values, grid } = parseFrame(result.output);
      this.state = state;
      this.values = values;
      this.paint(this, values, grid);
      this.#showTime(result.elapsed);
    } catch (error) {
      this.failed = true;
      // A stop ends the session, and a deadline ends the worker with it.
      this.#isOpen = false;
      this.readout.textContent = "Stopped";
      await msgBox("skull", this.title, `${error.message}\n\nThe source is open in Visual Blood 6.0.`);
      this.element.querySelector(".view-source").click();
      return;
    }
    if (this.values.msgbox !== undefined) {
      const [icon, text] = this.values.msgbox.split("|");
      this.ended = true;
      this.onpause?.();
      await msgBox(icon === "critical" ? "drop" : "info", this.title, text);
      this.ended = false;
      this.onresult?.();
    }
  }

  #showTime(elapsed) {
    this.#times.push(elapsed);
    if (this.#times.length > 31) this.#times.shift();
    const now = performance.now();
    // A pause does not count as a slow frame.
    if (now - this.#stamps.at(-1) > 250) this.#stamps = [];
    this.#stamps.push(now);
    if (this.#stamps.length > 31) this.#stamps.shift();
    const rate = ((this.#stamps.length - 1) * 1000) / (now - this.#stamps[0]);
    const speed = this.showsRate && this.#stamps.length >= 8 ? `, ${Math.round(rate)} FPS` : "";
    const middle = [...this.#times].sort((a, b) => a - b)[this.#times.length >> 1];
    this.readout.textContent = `VBA frame ${millis.format(elapsed / 1000)} ms, median ${millis.format(middle / 1000)} ms${speed}`;
    this.readout.dataset.median = middle;
  }

  text(selector, value) {
    this.element.querySelector(selector).textContent = value;
  }
}

/** Sizes a canvas for the screen's real pixels and returns a context in CSS pixels. */
function inkFor(canvas, width, height) {
  const ratio = Math.max(1, Math.round(devicePixelRatio));
  if (canvas.width !== width * ratio || canvas.height !== height * ratio) {
    canvas.width = width * ratio;
    canvas.height = height * ratio;
  }
  const ink = canvas.getContext("2d");
  ink.setTransform(ratio, 0, 0, ratio, 0, 0);
  return ink;
}

function bevel(ink, x, y, size, light, dark) {
  ink.fillStyle = light;
  ink.fillRect(x, y, size, 2);
  ink.fillRect(x, y, 2, size);
  ink.fillStyle = dark;
  ink.fillRect(x, y + size - 2, size, 2);
  ink.fillRect(x + size - 2, y, 2, size);
}

/** Paints rows of `.` and letters, `unit` pixels for each letter. */
function sprite(ink, x, y, unit, rows, colours) {
  rows.forEach((row, dy) => {
    [...row].forEach((letter, dx) => {
      if (letter === ".") return;
      ink.fillStyle = colours[letter];
      ink.fillRect(x + dx * unit, y + dy * unit, unit, unit);
    });
  });
}

const DROP = ["...R...", "...R...", "..RRR..", ".RPRRR.", ".PRRRR.", ".RRRRR.", "..RRR.."];
const BLOOD = { R: "#a80c1c", P: "#ff8f98", K: "#000000", W: "#ffffff" };

/** Calls `press(value)` when a pad button goes down and `release(value)` when it comes up. */
function padButtons(element, press, release = () => {}) {
  for (const button of element.querySelectorAll(".pad button")) {
    const value = Number(button.dataset.key);
    button.onpointerdown = (event) => {
      event.preventDefault();
      button.setPointerCapture(event.pointerId);
      press(value);
    };
    button.onpointerup = button.onpointercancel = () => release(value);
    // The keyboard reaches a pad button as a click without a pointer.
    button.onclick = (event) => {
      if (event.detail === 0) {
        press(value);
        release(value);
      }
    };
  }
}

function typing(event) {
  const inField = event.target instanceof Element && event.target.closest("input, textarea, select, .menu") !== null;
  return inField || event.altKey || event.ctrlKey || event.metaKey;
}

// ---- Blood Snake 98 ----

const CELL = 24;
const HEAD = { "<": [0, 1, 0, 1], ">": [1, 1, 0, 1], "^": [0, 0, 1, 0], v: [0, 1, 1, 0] };

function paintSnake(game, values, grid) {
  const left = 26;
  const above = 18;
  const ink = inkFor(game.canvas, left + grid.width * CELL + 1, above + grid.height * CELL + 1);
  ink.fillStyle = "#c0c0c0";
  ink.fillRect(0, 0, 1000, 1000);
  ink.fillStyle = "#ffffff";
  ink.fillRect(left, above, grid.width * CELL, grid.height * CELL);

  ink.font = "11px Tahoma, Arial, sans-serif";
  ink.textAlign = "center";
  ink.textBaseline = "middle";
  ink.fillStyle = "#000000";
  for (let x = 0; x < grid.width; x++) ink.fillText(String.fromCharCode(65 + x), left + (x + 0.5) * CELL, above / 2 + 1);
  for (let y = 0; y < grid.height; y++) ink.fillText(y + 1, left / 2, above + (y + 0.5) * CELL + 1);
  ink.fillStyle = "#d0c8c8";
  for (let x = 0; x <= grid.width; x++) ink.fillRect(left + x * CELL, 0, 1, above + grid.height * CELL);
  for (let y = 0; y <= grid.height; y++) ink.fillRect(0, above + y * CELL, left + grid.width * CELL, 1);

  grid.rows.forEach((row, cy) => {
    [...row].forEach((letter, cx) => {
      const x = left + cx * CELL + 1;
      const y = above + cy * CELL + 1;
      const size = CELL - 1;
      if (letter === "*") {
        sprite(ink, x + 1, y + 1, 3, DROP, BLOOD);
      } else if (letter !== ".") {
        const isHead = letter in HEAD || letter === "X";
        ink.fillStyle = isHead ? "#7a0613" : letter === "t" ? "#c63a48" : "#a80c1c";
        ink.fillRect(x, y, size, size);
        bevel(ink, x, y, size, isHead ? "#d91b2c" : "#ee6a75", "#4a0008");
        if (letter in HEAD) {
          const [x1, x2, y1, y2] = HEAD[letter];
          ink.fillStyle = "#ffffff";
          ink.fillRect(x + 4 + x1 * 10, y + 4 + y1 * 10, 5, 5);
          ink.fillRect(x + 4 + x2 * 10, y + 4 + y2 * 10, 5, 5);
        } else if (letter === "X") {
          sprite(ink, x + 4, y + 4, 3, ["W...W", ".W.W.", "..W..", ".W.W.", "W...W"], BLOOD);
        }
      }
    });
  });
  game.text(".score", values.score);
  game.text(".best", values.best);
  game.text(".hint", values.hint ?? "");
}

export function startSnake() {
  const game = new Game("snake", "Blood Snake 98", paintSnake);
  const keys = [];
  let timer = 0;
  game.idle = [0];

  const ticking = () => isActive("snake") && !game.failed && !game.ended;
  const loop = async () => {
    clearTimeout(timer);
    if (ticking()) await game.frame(keys.shift() ?? 0);
    clearTimeout(timer);
    if (ticking() && game.values.hint === undefined) timer = setTimeout(loop, Number(game.values.speed) || 120);
  };
  const press = (key) => {
    if (keys.length < 3) keys.push(key);
    if (game.values?.hint !== undefined || key === 32) loop();
  };
  const letters = { w: 38, a: 37, s: 40, d: 39 };
  addEventListener("keydown", (event) => {
    if (!isActive("snake") || typing(event)) return;
    const key = letters[event.key.toLowerCase()] ?? { ArrowLeft: 37, ArrowUp: 38, ArrowRight: 39, ArrowDown: 40 }[event.key];
    if (key === undefined) return;
    event.preventDefault();
    if (!event.repeat) press(key);
  });
  padButtons(game.element, press);
  game.onresult = () => {
    keys.length = 0;
    // The queue is still busy with the frame that ended the game.
    setTimeout(() => game.frame(32));
  };
  game.onfocus = loop;
  game.element.querySelector(".new-game").onclick = () => {
    keys.length = 0;
    game.restart();
  };
  return game;
}

// ---- BloodSweeper 98 ----

const TILE = 28;
const NUMBER = [, "#1a1ae6", "#0b7a2b", "#d91b2c", "#10106e", "#5a0009", "#0a7d7d", "#000000", "#707070"];
const MINE = ["...K...", ".KKKKK.", ".KWKKK.", "KKKKKKK", ".KKKKK.", ".KKKKK.", "...K..."];
const DIGIT = [0x77, 0x24, 0x5d, 0x6d, 0x2e, 0x6b, 0x7b, 0x25, 0x7f, 0x6f]; // Lit segments of 0 to 9.

/** A red counter with three digits, as every program had one. */
function paintCounter(canvas, value) {
  const ink = inkFor(canvas, 48, 27);
  ink.fillStyle = "#100002";
  ink.fillRect(0, 0, 48, 27);
  const text = value < 0 ? `-${String(-value).padStart(2, "0")}` : String(Math.min(value, 999)).padStart(3, "0");
  [...text].forEach((letter, i) => {
    const lit = letter === "-" ? 0x08 : DIGIT[letter];
    const x = 3 + i * 15;
    const bars = [[2, 0, 8, 2], [0, 2, 2, 8], [10, 2, 2, 8], [2, 10, 8, 2], [0, 12, 2, 8], [10, 12, 2, 8], [2, 20, 8, 2]];
    bars.forEach(([dx, dy, w, h], bar) => {
      ink.fillStyle = lit & (1 << bar) ? "#ff2a3f" : "#3a0409";
      ink.fillRect(x + dx, 2 + dy, w, h);
    });
  });
}

function paintMines(game, values, grid) {
  const ink = inkFor(game.canvas, grid.width * TILE, grid.height * TILE);
  grid.rows.forEach((row, cy) => {
    [...row].forEach((letter, cx) => {
      const x = cx * TILE;
      const y = cy * TILE;
      const covered = letter === "#" || letter === "F" || letter === "W";
      ink.fillStyle = letter === "X" ? "#d91b2c" : "#c0c0c0";
      ink.fillRect(x, y, TILE, TILE);
      if (covered) {
        bevel(ink, x, y, TILE, "#ffffff", "#808080");
      } else {
        ink.fillStyle = "#808080";
        ink.fillRect(x, y, TILE, 1);
        ink.fillRect(x, y, 1, TILE);
      }
      if (letter === "F" || letter === "W") sprite(ink, x + 4, y + 4, 3, DROP, BLOOD);
      if (letter === "M" || letter === "X") sprite(ink, x + 4, y + 4, 3, MINE, BLOOD);
      if (letter === "W") {
        ink.fillStyle = "#000000";
        for (let i = 4; i < TILE - 4; i++) {
          ink.fillRect(x + i, y + i, 2, 2);
          ink.fillRect(x + TILE - 2 - i, y + i, 2, 2);
        }
      }
      if (letter >= "1" && letter <= "8") {
        ink.fillStyle = NUMBER[letter];
        ink.font = "bold 18px Verdana, Tahoma, sans-serif";
        ink.textAlign = "center";
        ink.textBaseline = "middle";
        ink.fillText(letter, x + TILE / 2 + 0.5, y + TILE / 2 + 1.5);
      }
    });
  });
  if (document.activeElement === game.canvas && game.cursor !== undefined) {
    ink.strokeStyle = "#a80c1c";
    ink.lineWidth = 2;
    ink.strokeRect((game.cursor % 9) * TILE + 3, Math.floor(game.cursor / 9) * TILE + 3, TILE - 6, TILE - 6);
  }
  paintCounter(game.element.querySelector(".mines-left"), Number(values.mines));
  paintCounter(game.element.querySelector(".seconds"), Number(values.seconds));
  game.element.querySelector(".face").dataset.mood = ["calm", "calm", "won", "lost"][values.status];
  game.canvas.setAttribute("aria-label", `Mine field, ${values.mines} mines left. ${grid.rows.join(" / ")}`);
}

export function startMines() {
  const game = new Game("mines", "BloodSweeper 98", paintMines);
  const flagMode = game.element.querySelector(".flag-mode");
  game.idle = [0, 0, 0];

  const cellAt = (event) => {
    const area = game.canvas.getBoundingClientRect();
    return [
      Math.floor(((event.clientX - area.left) / area.width) * 9),
      Math.floor(((event.clientY - area.top) / area.height) * 9),
    ];
  };
  let held = 0;
  let wasHeld = false;
  game.canvas.onpointerdown = (event) => {
    wasHeld = false;
    game.cursor = undefined;
    if (event.pointerType === "mouse") return;
    // A long press is the right mouse button of a finger.
    const cell = cellAt(event);
    held = setTimeout(() => {
      wasHeld = true;
      game.frame(2, ...cell);
    }, 450);
  };
  game.canvas.onpointerup = game.canvas.onpointercancel = game.canvas.onpointerleave = () => clearTimeout(held);
  game.canvas.onclick = (event) => {
    if (!wasHeld) game.frame(flagMode.checked ? 2 : 1, ...cellAt(event));
  };
  game.canvas.oncontextmenu = (event) => {
    event.preventDefault();
    if (event.pointerType === "mouse" || event.pointerType === undefined) game.frame(2, ...cellAt(event));
  };
  game.canvas.onkeydown = (event) => {
    const step = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -9, ArrowDown: 9 }[event.key];
    const action = { Enter: 1, " ": 1, f: 2, F: 2 }[event.key];
    if (step === undefined && action === undefined) return;
    event.preventDefault();
    game.cursor ??= 40;
    if (step !== undefined) {
      const next = game.cursor + step;
      const sameRow = Math.abs(step) === 9 || Math.floor(next / 9) === Math.floor(game.cursor / 9);
      if (next >= 0 && next < 81 && sameRow) game.cursor = next;
    }
    game.frame(action ?? 0, game.cursor % 9, Math.floor(game.cursor / 9));
  };
  game.element.querySelector(".face").onclick = () => game.frame(4, 0, 0);
  setInterval(() => {
    if (isActive("mines") && game.values?.status === "1") game.frame(3, 0, 0);
  }, 1000);
  return game;
}

// ---- Dungeon 3D ----

const PICTURE_MS = 33;

function paintDungeon(game, values, grid) {
  const colours = values.palette.split(" ").map((c) => parseInt(c.slice(1), 16));
  game.canvas.width = grid.width;
  game.canvas.height = grid.height;
  const ink = game.canvas.getContext("2d");
  const image = ink.createImageData(grid.width, grid.height);
  let at = 0;
  for (const row of grid.rows) {
    for (const digit of row) {
      const colour = colours[digit] ?? 0;
      image.data[at++] = colour >> 16;
      image.data[at++] = (colour >> 8) & 255;
      image.data[at++] = colour & 255;
      image.data[at++] = 255;
    }
  }
  ink.putImageData(image, 0, 0);
}

export function startDungeon() {
  const game = new Game("dungeon", "Dungeon 3D", paintDungeon);
  let held = 0;
  let running = false;
  game.idle = [0];
  game.showsRate = true;

  /** Until the first key, the visitor looks around once. These are frames like any other. */
  let glances = matchMedia("(prefers-reduced-motion: reduce)").matches ? 0 : Math.round(256 / 3);
  const glance = setInterval(() => {
    if (glances === 0 || game.failed) clearInterval(glance);
    else if (isActive("dungeon") && game.state !== "" && !game.engine.busy) {
      glances -= 1;
      game.frame(8);
    }
  }, 80);

  // Pictures are only computed while a key is down.
  const loop = async () => {
    if (running) return;
    running = true;
    while (held !== 0 && isActive("dungeon") && !game.failed) {
      const start = performance.now();
      await game.frame(held);
      await new Promise((done) => setTimeout(done, Math.max(0, PICTURE_MS - (performance.now() - start))));
    }
    running = false;
  };
  const press = (bit) => {
    glances = 0;
    if (bit === 64) {
      game.frame(64);
    } else {
      held |= bit;
      loop();
    }
  };
  const release = (bit) => (held &= ~bit);
  const bits = {
    ArrowUp: 1, KeyW: 1, ArrowDown: 2, KeyS: 2, ArrowLeft: 4, KeyA: 4, ArrowRight: 8, KeyD: 8, KeyQ: 16, KeyE: 32, KeyM: 64,
  };
  addEventListener("keydown", (event) => {
    const bit = bits[event.code];
    if (bit === undefined || !isActive("dungeon") || typing(event)) return;
    event.preventDefault();
    if (!event.repeat) press(bit);
  });
  addEventListener("keyup", (event) => release(bits[event.code] ?? 0));
  addEventListener("blur", () => (held = 0));
  game.onpause = () => (held = 0);
  padButtons(game.element, press, release);
  game.element.querySelector(".new-game").onclick = () => game.restart();
  return game;
}

/** Starts a game when its window opens for the first time, and wakes it later. */
export function connect(game) {
  let started = false;
  game.element.addEventListener("shown", () => {
    if (!started) {
      started = true;
      game.reload();
    }
  });
  return () => {
    if (started) game.onfocus?.();
  };
}
