// vbgrep 98: counts lines of a log. The search is in vbgrep.bas and nowhere else.

import { msgBox } from "./desktop.js";
import { Engine, describe } from "./engine.js";
import { LOG_LINES, serverLog } from "./log.mjs";
import { programs, watchSource } from "./programs.js";

const MIB = 1 << 20;
/** A search for a text in every line needs less than half of a million. */
const BUDGET = 20_000_000n;
const EXCERPT_LINES = 60;
const count = new Intl.NumberFormat("en-US");
const millis = new Intl.NumberFormat("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export function startGrep() {
  const element = document.getElementById("window-grep");
  const $ = (selector) => element.querySelector(selector);
  const engine = new Engine();
  let log = null; // UTF-8 bytes.
  let excerpt = [];
  let isOpen = false;

  function writeLog() {
    const start = performance.now();
    const text = serverLog();
    log = new TextEncoder().encode(text);
    const time = performance.now() - start;
    excerpt = text.slice(0, 20_000).split("\n").slice(0, EXCERPT_LINES);
    $(".log").textContent = `${count.format(LOG_LINES)} lines, ${(log.length / MIB).toFixed(1)} MiB, written here in ${Math.round(time)} ms`;
  }

  /** Shows the start of the log, with the text marked where it stands. */
  function showExcerpt(needle) {
    const parts = [];
    for (const line of excerpt) {
      line.split(needle).forEach((piece, i) => {
        if (i > 0) {
          const mark = document.createElement("mark");
          mark.textContent = needle;
          parts.push(mark);
        }
        parts.push(piece);
      });
      parts.push("\n");
    }
    $(".excerpt").replaceChildren(...parts);
  }

  function check(result) {
    if (result.status !== 0) throw new Error(`${describe(result).text}\n\n${result.diagnostics.trim()}`.trim());
  }

  async function search() {
    const needle = $(".needle").value;
    if (needle === "" || engine.busy) return;
    $(".search").disabled = true;
    try {
      if (log === null) writeLog();
      if (!isOpen) {
        isOpen = true;
        const opened = await engine.open(programs.grep.source, { budget: BUDGET });
        check(opened);
        $(".timing").textContent = `vbgrep.bas compiled once, in ${millis.format(opened.elapsed / 1000)} ms`;
      }
      const result = await engine.invoke(programs.grep.calls, [log, needle]);
      check(result);
      const answer = result.output.trim();
      if (!/^-?\d+$/.test(answer)) throw new Error("CountMatches must return a whole number.");
      showExcerpt(needle);
      $(".verdict").textContent = `${count.format(Number(answer))} of ${count.format(LOG_LINES)} lines contain "${needle}"`;
      const speed = log.length / MIB / (result.elapsed / 1e6);
      $(".speed").textContent = `${millis.format(result.elapsed / 1000)} ms in VBA, ${count.format(Math.round(speed))} MiB/s, with the copy of the log into the engine`;
    } catch (error) {
      isOpen = false;
      $(".verdict").textContent = "Stopped";
      $(".speed").textContent = "";
      await msgBox("skull", "vbgrep 98", `${error.message}\n\nThe source is open in Visual Blood 6.0.`);
      $(".view-source").click();
    } finally {
      $(".search").disabled = false;
    }
  }

  $("form").onsubmit = (event) => {
    event.preventDefault();
    search();
  };
  $(".view-source").onclick = () => element.dispatchEvent(new CustomEvent("viewsource", { bubbles: true, detail: "grep" }));
  element.addEventListener("shown", () => {
    // The window paints first. Writing the log takes a moment.
    if (log === null) setTimeout(search, 30);
  });
  watchSource((name) => {
    if (name !== "grep") return;
    isOpen = false;
    search();
  });
}
