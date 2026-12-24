// Windows, taskbar, Start menu and message boxes.

import { paintIcons } from "./icons.js";

const NARROW = matchMedia("(max-width: 720px)");
const desk = document.getElementById("desk");
const tasks = document.getElementById("tasks");
const startButton = document.getElementById("start");
const startMenu = document.getElementById("start-menu");

const windows = new Map(); // By name: { name, element, task }.
let top = 10;
let active = null;
let onActivate = () => {};

/** Calls `listener(element or null)` whenever another window becomes active. */
export function watchActive(listener) {
  onActivate = listener;
}

export function isActive(name) {
  return active === name && !box.open;
}

function setActive(name) {
  if (active === name) return;
  active = name;
  for (const w of windows.values()) {
    w.element.classList.toggle("active", w.name === name);
    w.task?.setAttribute("aria-pressed", w.name === name);
  }
  onActivate(name === null ? null : windows.get(name).element);
}

/** Gives the front window the focus after another one went away. */
function activateFront() {
  const open = [...windows.values()].filter((w) => !w.element.hidden);
  open.sort((a, b) => b.element.style.zIndex - a.element.style.zIndex);
  if (open.length > 0) focusWindow(open[0].name);
  else setActive(null);
}

/** Keeps a window on the desk, with its title bar in reach. */
function place(element, x, y) {
  const maxX = Math.max(0, desk.clientWidth - element.offsetWidth);
  const maxY = Math.max(0, desk.clientHeight - element.offsetHeight);
  element.style.left = `${Math.round(Math.min(Math.max(0, x), maxX))}px`;
  element.style.top = `${Math.round(Math.min(Math.max(0, y), maxY))}px`;
}

export function focusWindow(name) {
  const { element } = windows.get(name);
  element.style.zIndex = ++top;
  setActive(name);
  if (!element.contains(document.activeElement)) element.focus({ preventScroll: true });
}

export function openWindow(name) {
  const w = windows.get(name);
  const { element } = w;
  closeStart();
  if (w.task === null) {
    w.task = document.createElement("button");
    w.task.type = "button";
    w.task.innerHTML = '<span class="icon"></span><span class="label"></span>';
    w.task.firstChild.dataset.icon = element.dataset.icon;
    w.task.lastChild.textContent = element.dataset.label;
    w.task.onclick = () => {
      if (element.hidden || active !== name) openWindow(name);
      else minimize(name);
    };
    paintIcons(w.task);
    tasks.append(w.task);
  }
  const wasHidden = element.hidden;
  element.hidden = false;
  if (!w.placed) {
    w.placed = true;
    // data-x and data-y are a share of the free space.
    place(
      element,
      (desk.clientWidth - element.offsetWidth) * element.dataset.x,
      (desk.clientHeight - element.offsetHeight) * element.dataset.y,
    );
  }
  focusWindow(name);
  if (wasHidden) element.dispatchEvent(new CustomEvent("shown"));
}

function minimize(name) {
  windows.get(name).element.hidden = true;
  activateFront();
}

function closeWindow(name) {
  const w = windows.get(name);
  w.element.hidden = true;
  w.task?.remove();
  w.task = null;
  w.element.dispatchEvent(new CustomEvent("closed"));
  activateFront();
}

function toggleMaximized(element) {
  const now = element.classList.toggle("maximized");
  element.querySelector(".maximize").setAttribute("aria-label", now ? "Restore" : "Maximize");
}

function makeDraggable(w, bar) {
  const { element } = w;
  bar.onpointerdown = (event) => {
    if (event.button !== 0 || event.target.closest("button") || NARROW.matches || element.classList.contains("maximized")) return;
    const dx = event.clientX - element.offsetLeft;
    const dy = event.clientY - element.offsetTop;
    bar.setPointerCapture(event.pointerId);
    bar.onpointermove = (move) => place(element, move.clientX - dx, move.clientY - dy);
    bar.onpointerup = bar.onpointercancel = () => {
      bar.onpointermove = bar.onpointerup = bar.onpointercancel = null;
    };
  };
  bar.ondblclick = (event) => {
    if (!event.target.closest("button") && element.dataset.resizable !== undefined) toggleMaximized(element);
  };
}

function addWindow(element) {
  const name = element.id.replace("window-", "");
  const w = { name, element, task: null, placed: false };
  windows.set(name, w);

  const bar = document.createElement("header");
  bar.className = "titlebar";
  bar.innerHTML =
    '<span class="icon"></span><h2></h2>' +
    '<button type="button" class="minimize" aria-label="Minimize"></button>' +
    '<button type="button" class="maximize" aria-label="Maximize"></button>' +
    '<button type="button" class="close" aria-label="Close"></button>';
  bar.querySelector(".icon").dataset.icon = element.dataset.icon;
  const title = bar.querySelector("h2");
  title.id = `${element.id}-title`;
  title.textContent = element.dataset.title;
  bar.querySelector(".minimize").onclick = () => minimize(name);
  bar.querySelector(".maximize").onclick = () => toggleMaximized(element);
  bar.querySelector(".maximize").disabled = element.dataset.resizable === undefined;
  bar.querySelector(".close").onclick = () => closeWindow(name);
  element.prepend(bar);
  element.tabIndex = -1;
  element.setAttribute("role", "region");
  element.setAttribute("aria-labelledby", title.id);
  element.addEventListener("pointerdown", () => {
    if (active !== name || element.style.zIndex < top) focusWindow(name);
  }, true);
  makeDraggable(w, bar);
}

export function setTitle(name, text) {
  document.getElementById(`window-${name}-title`).textContent = text;
}

// ---- Start menu ----

function closeStart() {
  startMenu.hidden = true;
  startButton.setAttribute("aria-expanded", "false");
}

function openStart() {
  startMenu.hidden = false;
  startButton.setAttribute("aria-expanded", "true");
  startMenu.querySelector("button").focus();
}

startButton.onclick = () => (startMenu.hidden ? openStart() : closeStart());
startMenu.onkeydown = (event) => {
  const items = [...startMenu.querySelectorAll("button")];
  const at = items.indexOf(document.activeElement);
  const next = { ArrowDown: at + 1, ArrowUp: at - 1, Home: 0, End: items.length - 1 }[event.key];
  if (next !== undefined) {
    event.preventDefault();
    items.at(next % items.length).focus();
  } else if (event.key === "Escape") {
    closeStart();
    startButton.focus();
  }
};
document.addEventListener("pointerdown", (event) => {
  if (!startMenu.hidden && !startMenu.contains(event.target) && !startButton.contains(event.target)) closeStart();
});

// ---- Message box ----

const box = document.getElementById("msgbox");
const waiting = [];

/** Shows a modal box and resolves when it is answered. `icon` names a pixel icon, or is "info". */
export function msgBox(icon, title, text) {
  return new Promise((resolve) => {
    waiting.push({ icon, title, text, resolve });
    if (!box.open) nextBox();
  });
}

function nextBox() {
  const { icon, title, text } = waiting[0];
  document.getElementById("msgbox-title").textContent = title;
  document.getElementById("msgbox-text").textContent = text;
  const picture = document.getElementById("msgbox-icon");
  picture.className = icon === "info" ? "info" : "";
  if (icon === "info") {
    delete picture.dataset.icon;
    picture.textContent = "i";
  } else {
    picture.dataset.icon = icon;
    paintIcons(box);
  }
  box.classList.toggle("alarm", icon !== "info");
  box.showModal();
}

box.onclose = () => {
  waiting.shift().resolve();
  if (waiting.length > 0) nextBox();
};

// A click beside the box flashes it, because nothing else can be used.
box.onpointerdown = (event) => {
  if (event.target !== box) return;
  box.classList.remove("flash");
  void box.offsetWidth; // Starts the animation again.
  box.classList.add("flash");
};

// ---- Setup ----

function tellTime() {
  const now = new Date();
  const clock = document.getElementById("clock");
  clock.textContent = now.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
  clock.dateTime = now.toISOString();
  clock.title = now.toLocaleDateString([], { dateStyle: "full" });
  setTimeout(tellTime, 60_000 - (now.getTime() % 60_000));
}

export function startDesktop() {
  for (const element of document.querySelectorAll(".desk > .window")) addWindow(element);
  for (const opener of document.querySelectorAll("[data-open]")) {
    opener.onclick = () => openWindow(opener.dataset.open);
  }
  paintIcons(document);
  tellTime();
  addEventListener("resize", () => {
    for (const { element } of windows.values()) {
      if (!element.hidden) place(element, element.offsetLeft, element.offsetTop);
    }
  });
}
