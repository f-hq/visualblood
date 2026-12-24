// How a page talks to a game that is written in Visual Basic. The desktop does the same in Blood, in
// apps/vb98/game.blood. The Node test of the engine uses this file.
//
// A game is a function, `Frame(state, ...)`. The desktop compiles the source once and calls Frame
// in that session for each picture. The result is the new state, a line with `---`, and drawing
// commands. The desktop hands the state back with the next call.

export const ENTRY = "Frame";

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
