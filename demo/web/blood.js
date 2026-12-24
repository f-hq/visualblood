// The two blood effects: the halftone wallpaper and the pixel drips under the active title bar.

// ---- Wallpaper ----

const SCREEN = 9; // Distance between two halftone dots, in pixels.

/** Light of the big drop at a point. The drop is 2 units high and its middle is at 0, 0. */
function dropLight(x, y) {
  const round = Math.hypot(x, y - 0.36) - 0.62;
  let edge = round;
  if (y < 0.1) {
    // The sides meet in a point at the top.
    const width = 0.6 * Math.pow(Math.max(0, (y + 1) / 1.1), 1.35);
    edge = Math.max(Math.abs(x) - width, -1 - y);
  }
  if (edge > 0) return 0;
  const shine = Math.max(0, 1 - Math.hypot(x + 0.26, y - 0.3) / 0.34);
  return Math.min(1, 0.3 + Math.min(0.42, -edge * 1.5) + shine * 0.45 - Math.max(0, x) * 0.28);
}

export function paintWallpaper(canvas) {
  const width = (canvas.width = innerWidth);
  const height = (canvas.height = innerHeight);
  const ink = canvas.getContext("2d");
  ink.fillStyle = "#0b0305";
  ink.fillRect(0, 0, width, height);

  const scale = Math.min(height * 0.36, width * 0.42);
  const middleX = width > 720 ? width * 0.68 : width * 0.5;
  const middleY = height * 0.46;
  for (let row = 0, y = 0; y < height + SCREEN; row++, y += SCREEN / 2) {
    for (let x = row % 2 ? SCREEN / 2 : 0; x < width + SCREEN; x += SCREEN) {
      const drop = dropLight((x - middleX) / scale, (y - middleY) / scale);
      const glow = 0.3 * Math.exp(-(((x - middleX) / width) ** 2 * 5 + ((y - height * 1.04) / height) ** 2 * 9));
      const light = drop || glow;
      const size = Math.round(SCREEN * 0.95 * Math.sqrt(light));
      if (size < 1) continue;
      ink.fillStyle = drop ? (drop > 0.78 ? "#c31a2e" : "#86101f") : "#3d0911";
      ink.fillRect(Math.round(x - size / 2), Math.round(y - size / 2), size, size);
    }
  }
}

// ---- Drips ----

const PIXEL = 2; // Size of a blood pixel.
const DEPTH = 26; // Longest way down, in blood pixels.
const STEP_MS = 90;

function newDrip(columns) {
  return {
    x: 2 + Math.floor(Math.random() * Math.max(1, columns - 6)),
    width: Math.random() < 0.4 ? 3 : 2,
    length: 0,
    goal: 4 + Math.floor(Math.random() * Math.random() * (DEPTH - 6)),
    wait: Math.floor(Math.random() * 60),
    hold: 20 + Math.floor(Math.random() * 60),
    drop: -1,
  };
}

/** Blood that creeps down from a title bar. The canvas lies behind the controls of the window. */
export class Drips {
  #canvas = document.createElement("canvas");
  #drips = [];
  #columns = 0;
  #timer = 0;
  #still = matchMedia("(prefers-reduced-motion: reduce)");
  #on = true;

  constructor() {
    this.#canvas.className = "drips";
    this.#canvas.setAttribute("aria-hidden", "true");
    const update = () => this.#update();
    this.#still.addEventListener("change", update);
    document.addEventListener("visibilitychange", update);
  }

  get on() {
    return this.#on;
  }

  set on(value) {
    this.#on = value;
    this.#update();
  }

  /** Moves the blood to another window, or away with `null`. */
  attach(windowElement) {
    if (windowElement === null) {
      this.#canvas.remove();
    } else if (this.#canvas.parentElement !== windowElement) {
      windowElement.append(this.#canvas);
      this.#drips = [];
    }
    this.#update();
  }

  #update() {
    clearInterval(this.#timer);
    const host = this.#canvas.parentElement;
    this.#canvas.hidden = !this.#on;
    if (!this.#on || host === null || document.hidden) return;
    this.#fit();
    if (this.#still.matches) {
      // No motion: a few drips that have already dried.
      for (const drip of this.#drips) Object.assign(drip, { length: drip.goal, wait: 0, drop: -1 });
      this.#paint();
      return;
    }
    this.#timer = setInterval(() => {
      this.#fit();
      this.#step();
      this.#paint();
    }, STEP_MS);
  }

  #fit() {
    const columns = Math.floor(this.#canvas.parentElement.clientWidth / PIXEL) - 4;
    if (columns === this.#columns && this.#drips.length > 0) return;
    this.#columns = columns;
    this.#canvas.width = columns;
    this.#canvas.height = DEPTH + 6;
    this.#canvas.style.width = `${columns * PIXEL}px`;
    this.#canvas.style.height = `${(DEPTH + 6) * PIXEL}px`;
    this.#drips = Array.from({ length: Math.max(4, Math.round(columns / 24)) }, () => newDrip(columns));
  }

  #step() {
    this.#drips.forEach((drip, i) => {
      if (drip.wait > 0) drip.wait -= 1;
      else if (drip.drop >= 0) {
        drip.drop += 2;
        if (drip.drop > DEPTH + 6) this.#drips[i] = newDrip(this.#columns);
      } else if (drip.length < drip.goal) {
        // Thick blood starts fast and slows down.
        if (Math.random() < 0.55 - (0.4 * drip.length) / drip.goal) drip.length += 1;
      } else if (drip.hold > 0) drip.hold -= 1;
      else if (drip.goal > 9) drip.drop = drip.length;
      else if (drip.length > 0) this.#drips[i] = newDrip(this.#columns);
    });
  }

  #paint() {
    const ink = this.#canvas.getContext("2d");
    ink.clearRect(0, 0, this.#columns, DEPTH + 6);
    ink.fillStyle = "#8c0a18";
    ink.fillRect(0, 0, this.#columns, 1);
    for (const { x, width, length, drop } of this.#drips) {
      if (length === 0) continue;
      const y = drop < 0 ? length : Math.max(2, length - (drop - length));
      ink.fillStyle = "#8c0a18";
      ink.fillRect(x - 1, 0, width + 2, 2);
      ink.fillStyle = "#a80c1c";
      ink.fillRect(x, 0, width, y);
      if (length > 3 && drop < 0) ink.fillRect(x - 1, y - 2, width + 2, 2);
      ink.fillStyle = "#e8404f";
      if (length > 4) ink.fillRect(x, y - 3, 1, 2);
      if (drop >= 0) {
        ink.fillStyle = "#a80c1c";
        ink.fillRect(x, drop, 2, 3);
      }
    }
  }
}
