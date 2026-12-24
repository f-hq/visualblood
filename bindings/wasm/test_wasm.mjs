// Tests the built module in Node. Usage: node bindings/wasm/test_wasm.mjs target/visualblood.wasm
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { STATUS, VisualBlood } from "./visualblood.mjs";

const module = await WebAssembly.compile(readFileSync(process.argv[2]));
const raw = () => new WebAssembly.Instance(module).exports;
const repo = (path) => readFileSync(new URL(`../../${path}`, import.meta.url));
const vb = await VisualBlood.create(module);

const LOOP = "Sub Main()\nDim i As Long\nFor i = 1 To 1000\nNext\nDebug.Print i\nEnd Sub\n";
const FOREVER = repo("demo/web/examples/infinite_loop.bas");

function assertFails(result, status, text) {
  assert.equal(result.status, status, result.diagnostics);
  assert.equal(result.output, "");
  assert.ok(result.diagnostics.includes(text), result.diagnostics);
}

test("the module has no host imports", () => {
  assert.deepEqual(WebAssembly.Module.imports(module), []);
});

test("the direct engine probes keep their results", () => {
  const e = raw();
  assert.equal(e.vb_wasm_version(), 3);
  assert.equal(e.vb_cint_f64(2.5), 2);
  assert.equal(e.vb_cint_f64(3.5), 4);
  assert.equal(e.vb_fib_vm(10), 55);
});

test("hello.bas prints its line", () => {
  const source = repo("tests/examples/hello.bas");
  assert.deepEqual(vb.check(source), { status: 0, output: "", diagnostics: "" });
  assert.deepEqual(vb.run(source), { status: 0, output: "Hello, Visual Blood\n", diagnostics: "" });
});

test("fibonacci.bas prints 55", () => {
  const source = repo("tests/examples/fibonacci.bas");
  assert.deepEqual(vb.run(source), { status: 0, output: "55\n", diagnostics: "" });
});

test("the benchmark batch returns its checksum", () => {
  const source = repo("bench/cases/fib_recursive/fib_batch.bas");
  assertFails(vb.run(source), STATUS.LIMIT, "VB5002");
  assert.equal(vb.run(source, 100_000_000).output, "676500\n");
});

test("VbaProbes.bas gives the 12 rows that Excel gave", () => {
  const excel = JSON.parse(repo("tests/probes/observations/vba71-win64-excel-en-SG.json"));
  const source = repo("tests/probes/VbaProbes.bas");
  const canonical = source.toString("latin1").replaceAll("\r\n", "\n");
  const digest = createHash("sha256").update(canonical, "latin1").digest("hex");
  assert.equal(digest, excel.source.canonical_sha256, "Excel ran another version of the source");

  assert.equal(excel.result.rows.length, 12);
  assert.ok(excel.result.ends_with_crlf);
  const expected = excel.result.rows.map((row) => `${row}\r\n`).join("");
  for (const entry of ["VbaProbes.ProbeReport", "probereport"]) {
    assert.deepEqual(vb.run(source, { entry }), { status: 0, output: expected, diagnostics: "" });
  }
});

const ENTRIES =
  'Function Text() As String\nText = "a" & vbCrLf\nEnd Function\n' +
  'Function Number() As Integer\nDebug.Print "printed"\nNumber = 7\nEnd Function\n' +
  "Function Nil()\nNil = Null\nEnd Function\nSub Main()\nDebug.Print 1\nEnd Sub\n" +
  "Private Sub Hidden()\nEnd Sub\nSub Args(ByVal n As Long)\nEnd Sub\n";

test("an entry prints the program text and then the returned value", () => {
  const output = (entry) => vb.run(ENTRIES, { entry }).output;
  assert.equal(output("Module1.Text"), "a\r\n");
  assert.equal(output("number"), "printed\n7\n");
  assert.equal(output("Nil"), "Null\n");
  assert.equal(output("Main"), "1\n");
});

test("without an entry Sub Main runs, and the budget form still works", () => {
  for (const options of [undefined, {}, { entry: "" }, 0, 1000, 1000n, { maxInstructions: 1000 }]) {
    assert.equal(vb.run(ENTRIES, options).output, "1\n");
  }
  assertFails(vb.run(LOOP, { maxInstructions: 100 }), STATUS.LIMIT, "VB5002");
  assertFails(vb.run(LOOP, { maxInstructions: 100, entry: "Main" }), STATUS.LIMIT, "VB5002");
});

test("an entry that cannot run is refused", () => {
  for (const [entry, text] of [
    ["Hidden", "is Private"],
    ["Args", "has parameters"],
    ["Größe", "no procedure 'Größe'"],
    ["Other.Main", "not in module 'Module1'"],
    [Uint8Array.of(0xc3, 0x28), "entry is not valid UTF-8"],
  ]) {
    assertFails(vb.run(ENTRIES, { entry }), STATUS.INVALID, text);
  }
  assertFails(vb.run(ENTRIES, { entry: "x".repeat(2049) }), STATUS.LIMIT, "entry length 2049 exceeds");
});

test("a late syntax error gives a diagnostic and no output", () => {
  const source = 'Sub Main()\nDebug.Print "hi"\nx = = 1\nEnd Sub\n';
  assertFails(vb.run(source), STATUS.INVALID, "Module1.bas:3:5: [parse/VB2001]");
  assertFails(vb.check(source), STATUS.INVALID, "VB2001");
});

test("VBA errors and unsupported statements keep their status", () => {
  assertFails(vb.run("Sub Main()\nDebug.Print 2147483647 + 1\nEnd Sub\n"), STATUS.VBA_ERROR, "VB4006");
  assertFails(vb.run("Sub Main()\nGoSub Done\nEnd Sub\n"), STATUS.UNSUPPORTED, "VB2911");
});

test("a budget stops an endless loop, and the engine still works", () => {
  assert.equal(vb.check(FOREVER).status, 0);
  assertFails(vb.run(FOREVER, 1000), STATUS.LIMIT, "VB5002");
  assertFails(vb.run(FOREVER, 1000n), STATUS.LIMIT, "VB5002");
  assertFails(vb.run(FOREVER), STATUS.LIMIT, "VB5002");
  assertFails(vb.run(LOOP, 100), STATUS.LIMIT, "VB5002");
  assert.equal(vb.run(LOOP).output, "1001\n");
});

test("invalid UTF-8 and empty source are refused", () => {
  assertFails(vb.run(Uint8Array.of(0x27, 0xc3, 0x28)), STATUS.INVALID, "VB0003");
  assertFails(vb.run(""), STATUS.INVALID, "VB2100");
});

test("text outside ASCII survives both directions", () => {
  assert.equal(vb.run('Sub Main()\nDebug.Print "Größe 血 🩸"\nEnd Sub\n').output, "Größe 血 🩸\n");
});

test("pointers outside linear memory are refused before a read", () => {
  const e = raw();
  const diagnostics = () =>
    new TextDecoder().decode(new Uint8Array(e.memory.buffer, e.vb_wasm_diag_ptr() >>> 0, e.vb_wasm_diag_len()));
  for (const [ptr, len, text] of [
    [0, 0, "pointer is 0"],
    [0, 5, "pointer is 0"],
    [e.memory.buffer.byteLength - 4, 5, "outside linear memory"],
    [0xfffffff0, 0xffffffff, "outside linear memory"],
    [16, 0xffffffff, "outside linear memory"],
  ]) {
    assert.equal(e.vb_wasm_run(ptr, len, 0n), STATUS.INVALID);
    assert.ok(diagnostics().includes(text), diagnostics());
    assert.equal(e.vb_wasm_check(ptr, len, 0n), STATUS.INVALID);
    assert.equal(e.vb_wasm_run_entry(ptr, len, 0, 0, 0n), STATUS.INVALID);
    assert.match(diagnostics(), /^source (pointer|range) is /);
    if (len === 0) continue;
    assert.equal(e.vb_wasm_run_entry(16, 1, ptr, len, 0n), STATUS.INVALID);
    assert.match(diagnostics(), /^entry (pointer|range) is /);
  }
});

test("a successful check clears the text of the call before it", () => {
  const e = raw();
  assert.equal(e.vb_wasm_out_ptr(), 0);
  assert.equal(e.vb_wasm_run(0, 0, 0n), STATUS.INVALID);
  assert.ok(e.vb_wasm_diag_len() > 0);
  const source = repo("tests/examples/hello.bas");
  const ptr = e.vb_alloc(source.length) >>> 0;
  new Uint8Array(e.memory.buffer).set(source, ptr);
  assert.equal(e.vb_wasm_check(ptr, source.length, 0n), STATUS.OK);
  assert.deepEqual([e.vb_wasm_diag_ptr(), e.vb_wasm_diag_len(), e.vb_wasm_out_ptr(), e.vb_wasm_out_len()], [0, 0, 0, 0]);
  e.vb_free(ptr, source.length);
  e.vb_free(0, 0);
});

test("the wrapper reads through memory growth, and reuse does not leak", async () => {
  const fresh = await VisualBlood.create(module);
  const before = fresh.memoryBytes;
  const big = `${LOOP}'${"x".repeat(1_000_000)}\n`;
  assert.equal(fresh.run(big).output, "1001\n");
  assert.ok(fresh.memoryBytes > before, "the test must cause growth");
  assertFails(fresh.run(`'${"x".repeat(1 << 20)}`), STATUS.LIMIT, "1048576 bytes");

  for (let i = 0; i < 20; i++) fresh.run(big);
  const settled = fresh.memoryBytes;
  for (let i = 0; i < 2000; i++) fresh.run(LOOP, { entry: "Main" });
  for (let i = 0; i < 20; i++) fresh.run(big);
  assert.equal(fresh.memoryBytes, settled);
});

test("deep nesting and recursion stop at a limit without a trap", () => {
  const deep = `Sub Main()\nDebug.Print ${"(".repeat(5000)}1${")".repeat(5000)}\nEnd Sub\n`;
  assert.equal(vb.run(deep).status, STATUS.LIMIT);
  const recursive = "Function F(ByVal n As Long) As Long\nF = F(n)\nEnd Function\nSub Main()\nDebug.Print F(1)\nEnd Sub\n";
  assertFails(vb.run(recursive), STATUS.LIMIT, "VB5001");
});
