// The programs on the desktop. `source` is what runs now, `draft` what the editor shows.

export const programs = {
  dungeon: { file: "raycaster3d.bas", window: "dungeon" },
  snake: { file: "snake.bas", window: "snake" },
  mines: { file: "minesweeper.bas", window: "mines" },
  probes: { file: "VbaProbes.bas", window: "probes", entry: "VbaProbes.ProbeReport" },
  runaway: { file: "infinite_loop.bas" },
  hello: { file: "hello.bas" },
  fib: { file: "fib_batch.bas", budget: 100_000_000 },
};

const listeners = [];

/** Calls `listener(name)` when a program got a new source. */
export function watchSource(listener) {
  listeners.push(listener);
}

export function applySource(name, source) {
  programs[name].source = programs[name].draft = source;
  for (const listener of listeners) listener(name);
}

export async function loadPrograms(load) {
  await Promise.all(
    Object.values(programs).map(async (program) => {
      const text = await (await load(`examples/${program.file}`)).text();
      program.original = program.source = program.draft = text.replaceAll("\r\n", "\n");
    }),
  );
}
