// Writes a server log in memory, for the Node test of the engine. It is the start of the log that
// bench/cases/vbgrep/gen_log.py writes, byte for byte, so a count here is a count there.

/** 41,600 lines are 4.0 MiB. */
export const LOG_LINES = 41_600;

const WORDS = ["alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta", "iota", "kappa", "lambda", "mu"];
const LEVELS = ["ERROR", "WARN", "DEBUG"];
const digits = (n, width) => String(n).padStart(width, "0");

export function serverLog(lines = LOG_LINES) {
  const out = [];
  let s1 = 7;
  let s2 = 11;
  for (let i = 0; i < lines; i++) {
    s1 = (s1 * 251 + 11) % 32749;
    s2 = (s2 * 241 + 7) % 32719;
    const r = s1 * 32719 + s2;
    out.push(
      `2026-12-10T12:${digits(Math.floor(i / 60) % 60, 2)}:${digits(i % 60, 2)}Z level=${LEVELS[r % 20] ?? "INFO"} ` +
        `svc=svc-${digits(r % 32, 2)} host=node-${digits(r % 128, 3)} req=${digits(i, 7)} ms=${digits((r % 900) + 1, 3)} ` +
        `trace=${r.toString(16).padStart(8, "0")} msg=${WORDS[r % 12]}${i % 997 === 0 ? " NEEDLE_A" : ""}\n`,
    );
  }
  return out.join("");
}
