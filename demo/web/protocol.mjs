// How the desktop talks to a game that is written in Visual Basic.
//
// A game is a pure function, `Frame(state, ...)`. The desktop appends one procedure to the
// source, which calls Frame with literal arguments, and runs it. The game's own text stays as it
// is, so a diagnostic names the right line. The result is the new state, a line with `---`, and
// drawing commands.

export const ENTRY = "DesktopCall";

/** A VBA literal for a string or a whole number. */
export function literal(value) {
  if (typeof value === "number") return String(Math.trunc(value));
  if (/[\r\n]/.test(value)) throw new RangeError("the state must be one line");
  return `"${value.replaceAll('"', '""')}"`;
}

/** The source with a call of `Frame(...args)` at its end. */
export function frameSource(source, args) {
  const call = args.map(literal).join(", ");
  return `${source.trimEnd()}\n\nPublic Function ${ENTRY}() As String\n    ${ENTRY} = Frame(${call})\nEnd Function\n`;
}

/**
 * Splits the result of Frame. `values` holds the one-line commands by lowercase name, and `grid`
 * the rows of TILES or PIXELS.
 */
export function parseFrame(output) {
  const [state, mark, ...lines] = output.replaceAll("\r\n", "\n").split("\n");
  if (mark !== "---") throw new Error('Frame must return the state, a "---" line and drawing commands.');
  const values = {};
  for (let i = 0; i < lines.length; i++) {
    if (lines[i] === "") continue;
    const at = lines[i].indexOf(" ");
    const name = lines[i].slice(0, at < 0 ? undefined : at).toLowerCase();
    const value = at < 0 ? "" : lines[i].slice(at + 1);
    if (name !== "tiles" && name !== "pixels") {
      values[name] = value;
      continue;
    }
    const [width, height] = value.split(" ").map(Number);
    const rows = lines.slice(i + 1, i + 1 + height);
    if (!(width > 0 && height > 0) || rows.length !== height || rows.some((row) => row.length !== width)) {
      throw new Error(`${name.toUpperCase()} ${value} does not match the rows after it.`);
    }
    return { state, values, grid: { kind: name, width, height, rows } };
  }
  throw new Error("Frame returned no TILES or PIXELS.");
}
