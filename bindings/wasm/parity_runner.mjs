// Runs the programs of a plan through visualblood.wasm, for tools/diff/check_portable_parity.py.
// Usage: node parity_runner.mjs MODULE.wasm PLAN
// bindings/c/tests/parity_runner.c describes the plan and the report.
import { readFileSync } from "node:fs";
import { VisualBlood } from "./visualblood.mjs";

const [wasm, plan] = process.argv.slice(2);
const vb = await VisualBlood.create(readFileSync(wasm));
const hex = (text) => Buffer.from(text, "utf8").toString("hex");

for (const line of readFileSync(plan, "utf8").split("\n").slice(0, -1)) {
  const [name, entry, limit, ...fields] = line.split("\t");
  const modules = [];
  for (let i = 0; i < fields.length; i += 2) {
    modules.push({ kind: fields[i], name: fields[i + 1], source: readFileSync(fields[i + 1]) });
  }
  const { session, ...opened } = vb.openProject(modules, { maxInstructions: BigInt(limit) });
  const { status, output, diagnostics } = session?.call(entry) ?? opened;
  session?.close();
  console.log([name, status, hex(output), hex(diagnostics)].join("\t"));
}
