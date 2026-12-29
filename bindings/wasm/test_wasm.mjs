// Tests the built module in Node. Usage: node bindings/wasm/test_wasm.mjs target/visualblood.wasm
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { inflateRawSync } from "node:zlib";
import {
  decodeStepMessage,
  encodeEventArgs,
  encodeFileReply,
  encodeHostReply,
  encodeRaiseEvent,
  INVOKE_KIND,
  STATUS,
  STEP_NEED_HOST,
  TYPELIB,
  VisualBlood,
} from "./visualblood.mjs";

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
  assert.equal(e.vb_wasm_version(), 6);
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
  assertFails(vb.run("Sub Main()\nOn x GoTo 1, 2\nEnd Sub\n"), STATUS.UNSUPPORTED, "VB2911");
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

// ---- Sessions ----

const COUNTER = `
Private count As Long
Private log As String
Public Function Add(ByVal n As Long) As Long
    count = count + n
    Add = count
End Function
Public Function Note(ByVal text As String) As String
    log = log & text & "|"
    Note = log
End Function
Public Sub Fail(ByVal n As Long)
    count = count + 1
    Debug.Print 1 \\ n
End Sub
Public Sub Spin()
    Do
    Loop
End Sub
Private Sub Hidden()
End Sub
`;

function open(source, options) {
  const { session, ...result } = vb.openSession(source, options);
  assert.deepEqual(result, { status: STATUS.OK, output: "", diagnostics: "" });
  return session;
}

test("a session keeps its module variables from call to call", () => {
  const one = open(COUNTER);
  const two = open(COUNTER);
  assert.deepEqual(one.call("Add", 5), { status: 0, output: "5\n", diagnostics: "" });
  assert.equal(one.call("Module1.add", "7").output, "12\n");
  assert.equal(two.call("Add", 1).output, "1\n", "sessions share nothing");
  assert.equal(one.call("Add", -2).output, "10\n");
  assert.ok(two.close());
  assert.equal(one.call("Add", 0).output, "10\n");
  assert.ok(one.close());
});

test("arguments arrive whole, whatever is in them", () => {
  const session = open(COUNTER);
  const texts = ["", 'a"b', "one\r\ntwo", "Größe 血 🩸", "\0"];
  let expected = "";
  for (const text of texts) {
    expected += `${text}|`;
    assert.equal(session.call("Note", text).output, `${expected}\n`);
  }
  const long = "x".repeat(100_000);
  assert.equal(session.call("Note", long).output, `${expected}${long}|\n`);
  assert.equal(session.call("Note", Uint8Array.of(0xc3, 0xb6)).output, `${expected}${long}|ö|\n`);
  assertFails(session.call("Note", Uint8Array.of(0xc3, 0x28)), STATUS.INVALID, "argument 1 is not valid UTF-8");
  session.close();
});

test("a call that does not fit is refused, and the session goes on", () => {
  const session = open(COUNTER);
  assertFails(session.call("Add"), STATUS.INVALID, "has parameters");
  assertFails(session.call("Add", 1, 2), STATUS.INVALID, "has 1 parameters, got 2 arguments");
  assertFails(session.call("Add", "many"), STATUS.INVALID, "argument 1 of entry 'Add' does not fit");
  assertFails(session.call("Hidden"), STATUS.INVALID, "is Private");
  assertFails(session.call("Missing"), STATUS.INVALID, "no procedure 'Missing'");
  assertFails(session.call("Add", ...Array(61).fill(1)), STATUS.LIMIT, "at most 60 arguments");
  assertFails(session.call("Note", new Uint8Array((32 << 20) - 3)), STATUS.LIMIT, "exceeds the limit of 33554432");
  assert.equal(session.call("Add", 3).output, "3\n");
  session.close();
});

test("a VBA error keeps the session and what it had done", () => {
  const session = open(COUNTER);
  session.call("Add", 10);
  assertFails(session.call("Fail", 0), STATUS.VBA_ERROR, "[run/");
  assert.equal(session.call("Add", 1).output, "12\n");
  assert.equal(session.call("Fail", 1).output, "1\n");
  session.close();
});

test("the budget holds for each call, and a stop ends the session", () => {
  const session = open(COUNTER, { maxInstructions: 5000 });
  for (let i = 0; i < 5000; i++) assert.equal(session.call("Add", 1).status, 0);
  assertFails(session.call("Spin"), STATUS.LIMIT, "VB5002");
  assertFails(session.call("Add", 1), STATUS.LIMIT, "VB5005");
  assert.ok(session.close());
  assert.equal(vb.run(LOOP).output, "1001\n", "the instance goes on");
});

test("a source that does not compile opens no session", () => {
  const { session, ...result } = vb.openSession("Sub Main()\nx = = 1\nEnd Sub\n");
  assert.equal(session, null);
  assertFails(result, STATUS.INVALID, "Module1.bas:2:5: [parse/VB2001]");
});

test("a closed session stays closed", () => {
  const session = open(COUNTER);
  assert.equal(session.close(), true);
  assert.equal(session.close(), false);
  assertFails(session.call("Add", 1), STATUS.INVALID, "no such session");
  const next = open(COUNTER);
  assert.equal(session.close(), false, "an old handle does not reach a new session");
  assert.equal(next.call("Add", 1).output, "1\n");
  next.close();
});

test("the session exports refuse a bad handle and a damaged argument list", () => {
  const e = raw();
  const diagnostics = () =>
    new TextDecoder().decode(new Uint8Array(e.memory.buffer, e.vb_wasm_diag_ptr() >>> 0, e.vb_wasm_diag_len()));
  assert.equal(e.vb_wasm_session_handle(), 0n);
  for (const handle of [0n, 1n, 12345678901n, 0xffffffffffffffffn]) {
    assert.equal(e.vb_wasm_session_call(handle, 0, 0, 0, 0), STATUS.INVALID);
    assert.match(diagnostics(), /no such session/);
    assert.equal(e.vb_wasm_session_close(handle), 0);
  }
  const place = (bytes) => {
    const ptr = e.vb_alloc(bytes.length) >>> 0;
    new Uint8Array(e.memory.buffer).set(bytes, ptr);
    return [ptr, bytes.length];
  };
  assert.equal(e.vb_wasm_session_open(...place(new TextEncoder().encode(COUNTER)), 0n), STATUS.OK);
  const session = e.vb_wasm_session_handle();
  assert.notEqual(session, 0n);
  const entry = place(new TextEncoder().encode("Note"));
  for (const [bytes, text] of [
    [[1, 0, 0], /cut off/],
    [[2, 0, 0, 0, 65], /cut off/],
    [[255, 255, 255, 255, 65], /cut off/],
    [[2, 0, 0, 0, 0xc3, 0x28], /argument 1 is not valid UTF-8/],
  ]) {
    assert.equal(e.vb_wasm_session_call(session, ...entry, ...place(bytes)), STATUS.INVALID);
    assert.match(diagnostics(), text);
  }
  assert.equal(e.vb_wasm_session_call(session, ...entry, 0xfffffff0, 0xffffffff), STATUS.INVALID);
  assert.equal(e.vb_wasm_session_call(session, ...entry, 0, 4), STATUS.INVALID);
  assert.equal(e.vb_wasm_session_handle(), 0n, "only an open sets the handle");
  assert.equal(e.vb_wasm_session_call(session, ...entry, ...place([1, 0, 0, 0, 65])), STATUS.OK);
  assert.equal(e.vb_wasm_session_close(session), 1);
});

// ---- Projects ----

const conformance = (path) => repo(`tests/conformance/${path}`);
const LIFE = [
  { name: "Case.bas", source: conformance("classes/initialize-terminate/Case.bas") },
  { name: "LifeItem.cls", kind: "class", source: conformance("classes/initialize-terminate/LifeItem.cls") },
  { name: "LifeLogger.bas", kind: "standard", source: conformance("classes/initialize-terminate/LifeLogger.bas") },
];

test("a project with a class gives what Excel gave", () => {
  const rows = JSON.parse(conformance("observations/vba71-win64-excel-en-SG.json")).result.rows;
  const wanted = rows.find((row) => row.startsWith("classes.initialize-terminate|")).split("|").slice(1).join("|");
  const { session, ...result } = vb.openProject(LIFE);
  assert.deepEqual(result, { status: STATUS.OK, output: "", diagnostics: "" });
  for (let i = 0; i < 2; i++) assert.equal(session.call("Case.Probe").output, `${wanted}\n`);
  assert.ok(session.close());
});

test("a project keeps its variables, and names its modules in diagnostics", () => {
  const { session } = vb.openProject([
    { name: "src/A.bas", source: "Public total As Long\nPublic Function Add(ByVal n As Long) As Long\nB.Bump n\nAdd = total\nEnd Function\n" },
    { name: "B.bas", source: "Public Sub Bump(ByVal n As Long)\ntotal = total + 10 \\ n\nEnd Sub\n" },
  ]);
  assert.equal(session.call("A.Add", 2).output, "5\n");
  assert.equal(session.call("Add", 1).output, "15\n");
  assertFails(session.call("Add", 0), STATUS.VBA_ERROR, "B.bas:2:");
  session.close();
  const { session: none, ...failed } = vb.openProject([LIFE[0], { name: "Bad.cls", kind: "class", source: "x = = 1\n" }]);
  assert.equal(none, null);
  assertFails(failed, STATUS.INVALID, "Bad.cls:1:");
});

test("a project that is empty, too large or damaged is refused", () => {
  const refused = (modules, status, text, options) => {
    const { session, ...result } = vb.openProject(modules, options);
    assert.equal(session, null);
    assertFails(result, status, text);
  };
  refused([], STATUS.INVALID, "project");
  refused(Array(4097).fill({ source: "" }), STATUS.LIMIT, "at most 4096 modules");
  refused([{ name: "n".repeat(1025), source: "" }], STATUS.LIMIT, "name of module 1");
  const half = `'${"x".repeat(600_000)}\n`;
  refused([{ name: "A.bas", source: half }, { name: "B.bas", source: half }], STATUS.LIMIT, "B.bas:");
  assert.throws(() => vb.openProject([{ kind: "form", source: "" }]), TypeError);

  const e = raw();
  const send = (bytes) => {
    const ptr = e.vb_alloc(bytes.length) >>> 0;
    new Uint8Array(e.memory.buffer).set(bytes, ptr);
    assert.equal(e.vb_wasm_session_open_project(ptr, bytes.length, 0n), STATUS.INVALID);
    assert.equal(e.vb_wasm_session_handle(), 0n);
    return new TextDecoder().decode(new Uint8Array(e.memory.buffer, e.vb_wasm_diag_ptr() >>> 0, e.vb_wasm_diag_len()));
  };
  const word = (n) => [n & 255, (n >> 8) & 255, (n >> 16) & 255, n >>> 24];
  assert.match(send([0, 0, 0]), /cut off/);
  assert.match(send([...word(0), ...word(1), ...word(1), 65]), /cut off/);
  assert.match(send([...word(0), ...word(0xffffffff), ...word(0xffffffff), 65]), /cut off/);
  assert.match(send([...word(2), ...word(0), ...word(0)]), /module 1 has the unknown kind 2/);
  assert.match(send([...word(0), ...word(2), ...word(0), 0xc3, 0x28]), /name of module 1 is not valid UTF-8/);
  assert.equal(e.vb_wasm_session_open_project(0xfffffff0, 0xffffffff, 0n), STATUS.INVALID);
});

test("thousands of frames and sessions do not grow the memory", async () => {
  const fresh = await VisualBlood.create(module);
  const source = repo("demo/web/examples/snake.bas");
  const play = (frames) => {
    const { session } = fresh.openSession(source);
    let state = "";
    for (let i = 0; i < frames; i++) {
      const result = session.call("Frame", state, 0, i);
      assert.equal(result.status, 0, result.diagnostics);
      state = result.output.slice(0, result.output.indexOf("\n"));
    }
    session.close();
  };
  for (let i = 0; i < 20; i++) play(20);
  const settled = fresh.memoryBytes;
  play(5000);
  for (let i = 0; i < 200; i++) play(2);
  assert.equal(fresh.memoryBytes, settled);
});

test("preflight rejects invalid types, bad limits, and oversized buffers", () => {
  assert.equal(vb.isDead, false);
  assert.throws(() => vb.check(123), TypeError);
  assert.throws(() => vb.run("Sub Main()\nEnd Sub\n", { entry: 42 }), TypeError);
  assert.throws(() => vb.run("Sub Main()\nEnd Sub\n", { maxInstructions: -1 }), RangeError);
  assert.throws(() => vb.run("Sub Main()\nEnd Sub\n", { maxInstructions: 1.5 }), RangeError);
  assert.throws(() => vb.run("Sub Main()\nEnd Sub\n", { maxInstructions: -1n }), RangeError);
  assert.throws(() => vb.run(new Uint8Array(64 * 1024 * 1024 + 1)), RangeError);
  const { session } = vb.openSession("Sub Main()\nEnd Sub\n");
  assert.throws(() => session.call(99), TypeError);
  session.close();
  assert.equal(vb.isDead, false, "preflight errors must not poison the instance");
});

test("a WebAssembly trap poisons the instance and refuses later calls", async () => {
  const real = raw();
  const wrapped = {
    ...real,
    vb_wasm_run: () => {
      throw new WebAssembly.RuntimeError("unreachable");
    },
  };
  const fresh = new VisualBlood(wrapped);
  const { session } = fresh.openSession(COUNTER);
  assert.equal(session.call("Add", 2).output, "2\n");
  assert.throws(() => fresh.run("Sub Main()\nEnd Sub\n"), WebAssembly.RuntimeError);
  assert.equal(fresh.isDead, true);
  wrapped.vb_wasm_run = real.vb_wasm_run;
  assert.throws(() => fresh.check("Sub Main()\nEnd Sub\n"), /trapped/i);
  assert.throws(() => fresh.run("Sub Main()\nEnd Sub\n"), /trapped/i);
  assert.throws(() => fresh.openSession(COUNTER), /trapped/i);
  assert.throws(() => fresh.openProject([{ source: COUNTER }]), /trapped/i);
  assert.throws(() => session.call("Add", 1), /trapped/i);
  assert.throws(() => session.close(), /trapped/i);
});

// ---- WASM v6: TLV vectors, unified inspectOffice, and zero-import stepped hosted execution ----

const WORD_EVENT_DOCM = Buffer.from(
  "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" +
    "SwUGAAAAAAUABQBEAQAAKwcAAAAA",
  "base64"
);

function normalizeVectorValue(v) {
  if (!v || typeof v !== "object") return v;
  if (v.kind === "currency") return { kind: "currency", value: BigInt(v.value) };
  if (v.kind === "object") {
    return {
      kind: "object",
      handle: {
        sessionId: BigInt(v.handle.sessionId),
        objectId: v.handle.objectId,
        generation: v.handle.generation,
      },
    };
  }
  if (v.kind === "array") return { kind: "array", items: v.items.map(normalizeVectorValue) };
  if (v.kind === "array2d") return { ...v, items: v.items.map(normalizeVectorValue) };
  return v;
}

function normalizeVectorReply(r) {
  return Object.hasOwn(r, "ok") ? { ok: normalizeVectorValue(r.ok) } : r;
}

test("TLV v1 golden vectors match byte-for-byte", () => {
  const vectors = JSON.parse(readFileSync(new URL("./tlv_vectors.json", import.meta.url), "utf8"));
  for (const vec of vectors.host_replies) {
    const encoded = encodeHostReply(normalizeVectorReply(vec.reply));
    assert.equal(Buffer.from(encoded).toString("hex"), vec.hex, `host_reply vector ${vec.name}`);
  }
  for (const vec of vectors.event_args) {
    const encoded = encodeEventArgs(vec.args.map(normalizeVectorValue));
    assert.equal(Buffer.from(encoded).toString("hex"), vec.hex, `event_args vector ${vec.name}`);
  }
  for (const vec of vectors.step_messages) {
    const decoded = decodeStepMessage(Buffer.from(vec.hex, "hex"));
    const expected = structuredClone(vec.expected);
    if (expected.freed) {
      expected.freed = expected.freed.map((h) => ({ ...h, sessionId: BigInt(h.sessionId) }));
    }
    if (expected.receiver) {
      expected.receiver = { ...expected.receiver, sessionId: BigInt(expected.receiver.sessionId) };
    }
    if (expected.args) expected.args = expected.args.map(normalizeVectorValue);
    assert.deepEqual(decoded, expected, `step_message vector ${vec.name}`);
  }
  for (const vec of vectors.raise_events ?? []) {
    const src = { ...vec.source, sessionId: BigInt(vec.source.sessionId) };
    const encoded = encodeRaiseEvent(src, vec.eventName, vec.args.map(normalizeVectorValue));
    assert.equal(Buffer.from(encoded).toString("hex"), vec.hex, `raise_event vector ${vec.name}`);
  }
  for (const vec of vectors.file_replies ?? []) {
    const encoded = encodeFileReply(vec.reply);
    assert.equal(Buffer.from(encoded).toString("hex"), vec.hex, `file_reply vector ${vec.name}`);
  }
});

test("unified inspectOffice returns schema_version 1, ProgramInfo with arity/is_function, and modules", () => {
  const res = vb.inspectOffice(WORD_EVENT_DOCM, TYPELIB.WORD);
  assert.equal(res.status, STATUS.OK, res.diagnostics);
  assert.equal(res.info.schema_version, 1);
  assert.equal(res.info.view_locked, false);
  assert.equal(res.info.compile_diagnostics.length, 0);
  const thisDoc = res.info.modules.find((m) => m.name === "ThisDocument");
  assert.ok(thisDoc, "ThisDocument module present");
  assert.equal(thisDoc.kind, "document");
  assert.equal(thisDoc.host_type, "Word.Document");
  assert.equal(typeof thisDoc.source, "string");
  assert.ok(res.info.program_info, "program_info derived");
  assert.ok(
    res.info.program_info.handlers.some((h) => h.source === "Word.Document" && h.event === "Open"),
    "Document_Open handler detected"
  );
  assert.ok(
    res.info.program_info.handlers.some((h) => h.event === "DocumentBeforeSave"),
    "WithEvents DocumentBeforeSave handler detected"
  );

  // View-locked vbaProject.bin: inspectOffice returns view_locked: true, omits source (null),
  // and still derives ProgramInfo without executing any macro code.
  const idx = WORD_EVENT_DOCM.indexOf("word/vbaProject.bin");
  const compLen = WORD_EVENT_DOCM.readUInt32LE(idx - 12);
  const comp = WORD_EVENT_DOCM.subarray(idx + "word/vbaProject.bin".length, idx + "word/vbaProject.bin".length + compLen);
  const lockedBin = Buffer.from(inflateRawSync(comp));
  const needle = Buffer.from('Name="Project"\r\n', "latin1");
  const replacement = Buffer.from('CMG="AABBCCDD"\r\n', "latin1");
  const at = lockedBin.indexOf(needle);
  assert.ok(at >= 0 && needle.length === replacement.length);
  replacement.copy(lockedBin, at);

  const locked = vb.inspectOffice(lockedBin, TYPELIB.WORD);
  assert.equal(locked.status, STATUS.OK, locked.diagnostics);
  assert.equal(locked.info.schema_version, 1);
  assert.equal(locked.info.view_locked, true);
  assert.ok(locked.info.modules.length >= 1);
  for (const m of locked.info.modules) {
    assert.equal(m.source, null, `view-locked module ${m.name} must omit source`);
  }
  assert.ok(
    locked.info.program_info?.handlers.some((h) => h.source === "Word.Document" && h.event === "Open"),
    "view-locked inspectOffice still derives ProgramInfo handlers"
  );
});

test("stepped hosted Word .docm supports ThisDocument identity, Document_Open, WithEvents ByRef Cancel, async host, and zero handle leaks", async () => {
  const SID = 777n;
  const DOC_H = { sessionId: SID, objectId: 1, generation: 1 };
  const APP_H = { sessionId: SID, objectId: 2, generation: 1 };
  const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;

  for (const mode of ["sync", "async"]) {
    const live = new Set([keyOf(DOC_H)]);
    const host = {
      sessionId: SID,
      roots: ["ActiveDocument", "ThisDocument", "Application"],
      getRoot(name) {
        const lower = name.toLowerCase();
        const h = lower === "application" ? APP_H : lower === "activedocument" || lower === "thisdocument" ? DOC_H : null;
        if (!h) return { err: { kind: "unknown_root", name } };
        live.add(keyOf(h));
        return mode === "async" ? Promise.resolve(h) : h;
      },
      invoke(receiver, member, invokeKind, args) {
        const lower = member.toLowerCase();
        let val;
        if (receiver.objectId === 1 && lower === "name" && invokeKind === INVOKE_KIND.PROPERTY_GET) {
          val = { kind: "string", value: "DocFromWasm" };
        } else if (receiver.objectId === 1 && lower === "application" && invokeKind === INVOKE_KIND.PROPERTY_GET) {
          live.add(keyOf(APP_H));
          val = { kind: "object", handle: APP_H };
        } else {
          return { err: { kind: "unknown_member", name: member } };
        }
        return mode === "async" ? Promise.resolve(val) : val;
      },
      releaseHandle(h) {
        live.delete(keyOf(h));
      },
    };

    const opened = vb.openOfficeHosted(WORD_EVENT_DOCM, host, {
      typelibs: TYPELIB.WORD,
      sessionId: SID,
      docHandles: { ThisDocument: DOC_H },
      limits: { maxHostRequests: 5000 },
    });
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const sess = opened.session;

    // Pure sync O(1) listener check works immediately via docHandles.
    assert.equal(sess.hasListener(DOC_H, "Open"), true);
    assert.equal(sess.hasListener(DOC_H, "UnknownEvent"), false);

    // Verify ActiveDocument Is ThisDocument and document property access via stepped call.
    const idOut =
      mode === "async"
        ? await sess.callAsync("ThisDocument.CheckIdentity")
        : sess.call("ThisDocument.CheckIdentity");
    assert.equal(idOut.status, STATUS.OK, idOut.diagnostics);
    assert.equal(idOut.output, "DocFromWasm|True\n");

    // Raise Document_Open lifecycle event.
    const openEv =
      mode === "async" ? await sess.raiseEventAsync(DOC_H, "Open", []) : sess.raiseEvent(DOC_H, "Open", []);
    assert.equal(openEv.status, STATUS.OK, openEv.diagnostics);
    assert.equal(openEv.output, "opened\n");

    // Hook WithEvents App = Application, then verify App_DocumentBeforeSave flips ByRef Cancel to true.
    const hookOut = mode === "async" ? await sess.callAsync("ThisDocument.Hook") : sess.call("ThisDocument.Hook");
    assert.equal(hookOut.status, STATUS.OK, hookOut.diagnostics);
    assert.equal(sess.hasListener(APP_H, "DocumentBeforeSave"), true);
    const saveArgs = [
      { kind: "object", handle: DOC_H },
      { kind: "bool", value: false },
      { kind: "bool", value: false },
    ];
    const saveEv =
      mode === "async"
        ? await sess.raiseEventAsync(APP_H, "DocumentBeforeSave", saveArgs)
        : sess.raiseEvent(APP_H, "DocumentBeforeSave", saveArgs);
    assert.equal(saveEv.status, STATUS.OK, saveEv.diagnostics);
    assert.equal(saveEv.output, "before-save\n");
    assert.deepEqual(saveEv.args[2], { kind: "bool", value: true });

    // Close drains every remaining handle cleanly.
    assert.equal(sess.close(), true);
    assert.equal(sess.close(), false);
    assert.equal(live.size, 0, `leaked handles in ${mode} mode: ${[...live].join(", ")}`);
  }
});

test("stepped hosted project covers Missing, InvokeNamed, _NewEnum Array, VbaError, Denied, arity/is_function, and cancel", () => {
  const SID = 42n;
  const DOC_H = { sessionId: SID, objectId: 1, generation: 1 };
  const ITEM1_H = { sessionId: SID, objectId: 10, generation: 1 };
  const ITEM2_H = { sessionId: SID, objectId: 11, generation: 1 };
  const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
  const live = new Set();

  const src = [
    "Public Sub RunDemo()",
    "  Dim r As Object",
    "  Set r = ActiveDocument.Range(, 5)",
    "  Debug.Print r.Text",
    "  Debug.Print ActiveDocument.FindText(What:=\"abc\", MatchCase:=True)",
    "  Dim p As Object",
    "  For Each p In ActiveDocument.Paragraphs",
    "    Debug.Print p.Text",
    "  Next p",
    "  On Error Resume Next",
    "  Debug.Print ActiveDocument.Boom",
    "  Debug.Print \"ERR=\" & Err.Number",
    "End Sub",
    "Public Sub DeniedCall()",
    "  On Error Resume Next",
    "  Debug.Print ActiveDocument.Secret",
    "  Debug.Print \"SHOULD_NOT_RUN\"",
    "End Sub",
    "Public Function Add(ByVal a As Long, ByVal b As Long) As Long",
    "  Add = a + b",
    "End Function",
    "Public Sub Spin()",
    "  Debug.Print \"before-cancel\"",
    "  Dim s As String",
    "  Dim i As Long",
    "  For i = 1 To 500000",
    "    If i = 1 Then s = ActiveDocument.Name",
    "  Next i",
    "End Sub",
  ].join("\n");

  let sawMissing = false;
  let sawNamed = false;
  let cancelSess = null;

  const host = {
    sessionId: SID,
    roots: ["ActiveDocument"],
    getRoot(name) {
      if (name.toLowerCase() === "activedocument") {
        live.add(keyOf(DOC_H));
        return DOC_H;
      }
      return { err: { kind: "unknown_root", name } };
    },
    invoke(receiver, member, invokeKind, args) {
      const m = member.toLowerCase();
      if (receiver.objectId === 1 && m === "range") {
        sawMissing = args.length === 2 && args[0].kind === "missing" && args[1].kind === "integer" && args[1].value === 5;
        live.add(keyOf(ITEM1_H));
        return { kind: "object", handle: ITEM1_H };
      }
      if (receiver.objectId === 1 && m === "paragraphs") {
        live.add(keyOf(DOC_H));
        return { kind: "object", handle: DOC_H };
      }
      if (receiver.objectId === 1 && m === "_newenum") {
        live.add(keyOf(ITEM1_H));
        live.add(keyOf(ITEM2_H));
        return {
          kind: "array",
          items: [
            { kind: "object", handle: ITEM1_H },
            { kind: "object", handle: ITEM2_H },
          ],
        };
      }
      if (receiver.objectId === 10 && m === "text") return { kind: "string", value: "P1" };
      if (receiver.objectId === 11 && m === "text") return { kind: "string", value: "P2" };
      if (receiver.objectId === 1 && m === "boom") {
        return { err: { kind: "vba", number: 4608, message: "Value out of range" } };
      }
      if (receiver.objectId === 1 && m === "secret") {
        return { err: { kind: "denied", message: "blocked by policy" } };
      }
      if (receiver.objectId === 1 && m === "name") {
        if (cancelSess) cancelSess.cancel();
        return { kind: "string", value: "CancelMe" };
      }
      return { err: { kind: "unknown_member", name: member } };
    },
    invokeNamed(receiver, member, invokeKind, positional, named) {
      if (receiver.objectId === 1 && member.toLowerCase() === "findtext") {
        sawNamed =
          positional.length === 0 &&
          named.length === 2 &&
          named[0].name === "What" &&
          named[0].value.value === "abc" &&
          named[1].name === "MatchCase" &&
          named[1].value.value === true;
        return { kind: "long", value: 99 };
      }
      return { err: { kind: "unknown_member", name: member } };
    },
    releaseHandle(h) {
      live.delete(keyOf(h));
    },
  };

  const opened = vb.openProjectHosted([{ name: "Mod1.bas", kind: "standard", source: src }], host, {
    typelibs: TYPELIB.WORD,
    sessionId: SID,
    limits: { maxHostRequests: 2000 },
  });
  assert.equal(opened.status, STATUS.OK, opened.diagnostics);
  const sess = opened.session;

  const pinfo = sess.programInfo();
  assert.equal(pinfo.status, STATUS.OK);
  const runDemoInfo = pinfo.info.macros.find((m) => m.name === "RunDemo");
  const addInfo = pinfo.info.macros.find((m) => m.name === "Add");
  assert.deepEqual(runDemoInfo, { module: "Mod1", name: "RunDemo", arity: 0, is_function: false });
  assert.deepEqual(addInfo, { module: "Mod1", name: "Add", arity: 2, is_function: true });

  const demo = sess.call("RunDemo");
  assert.equal(demo.status, STATUS.OK, demo.diagnostics);
  assert.equal(sawMissing, true);
  assert.equal(sawNamed, true);
  assert.equal(demo.output, "P1\n99\nP1\nP2\nERR=4608\n");

  // HostError.Denied stops with uncatchable VB4001 even under On Error Resume Next.
  const denied = sess.call("DeniedCall");
  assert.equal(denied.status, STATUS.LIMIT);
  assert.equal(denied.errorCode, "VB4001");
  assert.equal(denied.ended, true);
  assert.equal(sess.close(), true);
  assert.equal(live.size, 0, "all handles released after policy stop + close");

  // Cooperative cancel mid-macro via step callback stops cleanly with VB5004 and releases handles.
  const opened2 = vb.openProjectHosted([{ name: "Mod1.bas", kind: "standard", source: src }], host, {
    typelibs: TYPELIB.WORD,
    sessionId: SID,
  });
  assert.equal(opened2.status, STATUS.OK);
  cancelSess = opened2.session;
  const cancelled = cancelSess.call("Spin");
  assert.equal(cancelled.status, STATUS.LIMIT);
  assert.equal(cancelled.errorCode, "VB5004");
  assert.equal(cancelled.output, "before-cancel\n");
  assert.equal(cancelled.ended, true);
  assert.equal(cancelSess.close(), true);
  assert.equal(live.size, 0, "all handles released after cancel + close");
});

test("R3 WASM TLV: bidirectional Array2D, CVErr Error(2042), exact vbaErrorNumber 4608, 65536 pass vs 65537 VB4003, and ThisDocument release discipline", () => {
  const SID = 909n;
  const SHEET_H = { sessionId: SID, objectId: 1, generation: 1 };
  const RANGE_H = { sessionId: SID, objectId: 2, generation: 1 };
  const DOC_H = { sessionId: SID, objectId: 3, generation: 1 };
  const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
  const live = new Set();
  const releases = [];
  let writtenMatrix = null;
  let writtenErr = null;
  let setCount = 0;

  const src = [
    "Public Sub MatrixAndErr()",
    "  Dim v As Variant",
    "  v = ActiveSheet.Range(\"A1:C2\").Value",
    "  Debug.Print LBound(v, 1) & \":\" & UBound(v, 1) & \",\" & LBound(v, 2) & \":\" & UBound(v, 2)",
    "  Debug.Print v(2, -1) & \"|\" & v(2, 0) & \"|\" & IsError(v(2, 1)) & \"|\" & CStr(v(2, 1))",
    "  Dim out(1 To 2, 1 To 3) As Variant",
    "  out(1, 1) = 100: out(1, 2) = \"hi\": out(1, 3) = CVErr(2042)",
    "  out(2, 1) = True: out(2, 2) = Empty: out(2, 3) = 2.5",
    "  ActiveSheet.Range(\"A1:C2\").Value = out",
    "  ActiveSheet.Range(\"D1\").Value = CVErr(2007)",
    "End Sub",
    "Public Sub UncaughtHostErr()",
    "  Debug.Print ActiveSheet.Boom",
    "End Sub",
    "Public Sub ExactLimit()",
    "  Dim a(1 To 65536) As Long",
    "  a(65536) = 77",
    "  ActiveSheet.Accept a",
    "End Sub",
    "Public Sub OverLimit()",
    "  Dim a(1 To 65537) As Long",
    "  ActiveSheet.Accept a",
    "End Sub",
  ].join("\n");

  const host = {
    sessionId: SID,
    roots: ["ActiveSheet"],
    getRoot(name) {
      if (name.toLowerCase() === "activesheet") {
        live.add(keyOf(SHEET_H));
        return SHEET_H;
      }
      return { err: { kind: "unknown_root", name } };
    },
    invoke(receiver, member, invokeKind, args) {
      const m = member.toLowerCase();
      if (receiver.objectId === 1 && m === "range") {
        live.add(keyOf(RANGE_H));
        return { kind: "object", handle: RANGE_H };
      }
      if (receiver.objectId === 2 && m === "value" && invokeKind === INVOKE_KIND.PROPERTY_GET) {
        return {
          kind: "array2d",
          rows: 2,
          cols: 3,
          lowerRow: 2,
          lowerCol: -1,
          items: [
            { kind: "long", value: 10 },
            { kind: "string", value: "x" },
            { kind: "error", code: 2042 },
            { kind: "bool", value: true },
            { kind: "empty" },
            { kind: "double", value: 1.5 },
          ],
        };
      }
      if (receiver.objectId === 2 && m === "value" && invokeKind === INVOKE_KIND.PROPERTY_LET) {
        if (args[0].kind === "array2d") writtenMatrix = args[0];
        if (args[0].kind === "error") writtenErr = args[0];
        return { kind: "empty" };
      }
      if (receiver.objectId === 1 && m === "boom") {
        return { err: { kind: "vba", number: 4608, message: "Out of range" } };
      }
      if (receiver.objectId === 1 && m === "accept") {
        setCount++;
        return { kind: "long", value: args[0].items.length };
      }
      return { err: { kind: "unknown_member", name: member } };
    },
    releaseHandle(h) {
      releases.push(keyOf(h));
      live.delete(keyOf(h));
    },
  };

  const opened = vb.openProjectHosted([{ name: "Mod1.bas", kind: "standard", source: src }], host, {
    typelibs: TYPELIB.EXCEL,
    sessionId: SID,
    limits: { stringBytes: 64 * 1024 * 1024 },
  });
  assert.equal(opened.status, STATUS.OK, opened.diagnostics);
  const sess = opened.session;

  const r1 = sess.call("MatrixAndErr");
  assert.equal(r1.status, STATUS.OK, r1.diagnostics);
  assert.equal(r1.output, "2:3,-1:1\n10|x|True|Error 2042\n");
  assert.deepEqual(writtenMatrix, {
    kind: "array2d",
    rows: 2,
    cols: 3,
    lowerRow: 1,
    lowerCol: 1,
    items: [
      { kind: "integer", value: 100 },
      { kind: "string", value: "hi" },
      { kind: "error", code: 2042 },
      { kind: "bool", value: true },
      { kind: "empty" },
      { kind: "double", value: 2.5 },
    ],
  });
  assert.deepEqual(writtenErr, { kind: "error", code: 2007 });

  // Uncaught host VBA error 4608 must report exact vbaErrorNumber 4608 (not 999).
  const rErr = sess.call("UncaughtHostErr");
  assert.equal(rErr.status, STATUS.VBA_ERROR);
  assert.equal(rErr.errorCode, "VB4999");
  assert.equal(rErr.vbaErrorNumber, 4608);

  // Exact 65,536 array passes cleanly.
  const rOk = sess.call("ExactLimit");
  assert.equal(rOk.status, STATUS.OK, rOk.diagnostics);
  assert.equal(setCount, 1);

  // 65,537 array is refused with VB4003 (never silently truncated, host never called).
  const rOver = sess.call("OverLimit");
  assert.equal(rOver.status, STATUS.UNSUPPORTED);
  assert.equal(rOver.errorCode, "VB4003");
  assert.equal(rOver.ended, true);
  assert.equal(setCount, 1);
  assert.equal(sess.close(), true);
  assert.equal(live.size, 0);

  // ThisDocument identity must NOT release DOC_H early on ActiveDocument read, and releases once on close.
  const docLive = new Set([keyOf(DOC_H)]);
  const docReleases = [];
  const docHost = {
    sessionId: SID,
    roots: ["ActiveDocument", "ThisDocument", "Application"],
    getRoot(name) {
      const l = name.toLowerCase();
      if (l === "activedocument" || l === "thisdocument") {
        docLive.add(keyOf(DOC_H));
        return DOC_H;
      }
      return { err: { kind: "unknown_root", name } };
    },
    invoke(receiver, member) {
      if (receiver.objectId === 3 && member.toLowerCase() === "name") {
        return { kind: "string", value: "DocOK" };
      }
      return { err: { kind: "unknown_member", name: member } };
    },
    releaseHandle(h) {
      docReleases.push(keyOf(h));
      docLive.delete(keyOf(h));
    },
  };
  const docOpen = vb.openOfficeHosted(WORD_EVENT_DOCM, docHost, {
    typelibs: TYPELIB.WORD,
    sessionId: SID,
    docHandles: { ThisDocument: DOC_H },
  });
  assert.equal(docOpen.status, STATUS.OK, docOpen.diagnostics);
  const idRes = docOpen.session.call("ThisDocument.CheckIdentity");
  assert.equal(idRes.status, STATUS.OK, idRes.diagnostics);
  assert.equal(idRes.output, "DocOK|True\n");
  assert.equal(docReleases.length, 0, "ThisDocument handle must not be released while session is open");
  assert.equal(docOpen.session.close(), true);
  assert.equal(docReleases.length, 1, "ThisDocument handle must be released exactly once on close");
  assert.equal(docLive.size, 0);
});

test("R3/R4 WASM: async close barrier, bad host reply recovery, and real ExcelScenarios.bas + WordScenarios.bas end-to-end", async () => {
  // 1. Async close barrier: calling close() mid-await cancels cleanly and drains all handles on settle.
  {
    const SID = 1001n;
    const DOC_H = { sessionId: SID, objectId: 1, generation: 1 };
    const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
    const live = new Set();
    let sess = null;
    const host = {
      sessionId: SID,
      roots: ["ActiveDocument"],
      getRoot(name) {
        if (name.toLowerCase() === "activedocument") {
          live.add(keyOf(DOC_H));
          return DOC_H;
        }
        return { err: { kind: "unknown_root", name } };
      },
      async invoke(receiver, member) {
        if (member.toLowerCase() === "slow") {
          await Promise.resolve();
          assert.equal(sess.close(), true, "close() during in-flight async call defers cleanly");
          assert.equal(sess.close(), false, "duplicate deferred close() returns false");
          return { kind: "string", value: "late" };
        }
        return { err: { kind: "unknown_member", name: member } };
      },
      releaseHandle(h) {
        live.delete(keyOf(h));
      },
    };
    const opened = vb.openProjectHosted(
      [{ name: "M.bas", kind: "standard", source: "Public Sub Go()\nDebug.Print ActiveDocument.Slow\nDebug.Print ActiveDocument.Slow\nEnd Sub\n" }],
      host,
      { typelibs: TYPELIB.WORD, sessionId: SID }
    );
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    sess = opened.session;
    const res = await sess.callAsync("Go");
    assert.equal(res.status, STATUS.LIMIT);
    assert.equal(res.errorCode, "VB5004");
    assert.equal(sess.close(), false, "deferred close already ran on settle");
    assert.equal(live.size, 0, "all handles drained after async close barrier");
  }

  // 2. Host returning an unencodable JS HostValue settles cleanly with VB4003 (session not stuck).
  {
    const SID = 1002n;
    const DOC_H = { sessionId: SID, objectId: 1, generation: 1 };
    const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
    const live = new Set();
    const host = {
      sessionId: SID,
      roots: ["ActiveDocument"],
      getRoot(name) {
        if (name.toLowerCase() === "activedocument") {
          live.add(keyOf(DOC_H));
          return DOC_H;
        }
        return { err: { kind: "unknown_root", name } };
      },
      invoke() {
        return { kind: "byte", value: 999 }; // invalid byte range -> safeEncodeReply sends invalid_args
      },
      releaseHandle(h) {
        live.delete(keyOf(h));
      },
    };
    const opened = vb.openProjectHosted(
      [{ name: "M.bas", kind: "standard", source: "Public Sub Bad()\nDebug.Print ActiveDocument.X\nEnd Sub\n" }],
      host,
      { typelibs: TYPELIB.WORD, sessionId: SID }
    );
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const res = opened.session.call("Bad");
    assert.equal(res.status, STATUS.UNSUPPORTED);
    assert.equal(res.errorCode, "VB4003");
    assert.equal(opened.session.close(), true);
    assert.equal(live.size, 0);
  }

  // 3. Real tests/host/excel/ExcelScenarios.bas running end-to-end through target/visualblood.wasm!
  {
    const SID = 1003n;
    const excelSrc = repo("tests/host/excel/ExcelScenarios.bas");
    const colToNum = (letters) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + (ch.charCodeAt(0) - 64), 0);
    const numToCol = (n) => {
      let s = "";
      while (n > 0) {
        const rem = (n - 1) % 26;
        s = String.fromCharCode(65 + rem) + s;
        n = Math.floor((n - 1) / 26);
      }
      return s;
    };
    const parseA1 = (addr) => {
      const parts = addr.split(":");
      const one = (p) => {
        const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(p.trim());
        return [Number(m[2]), colToNum(m[1])];
      };
      const [r1, c1] = one(parts[0]);
      const [r2, c2] = parts.length === 2 ? one(parts[1]) : [r1, c1];
      return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
    };
    const runExcelScenario = (entry) => {
      const cells = new Map();
      const objs = new Map();
      let nextId = 10;
      const live = new Set();
      const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
      const makeHandle = (obj) => {
        const id = nextId++;
        const h = { sessionId: SID, objectId: id, generation: 1 };
        objs.set(id, obj);
        live.add(keyOf(h));
        return h;
      };
      const SHEET_H = makeHandle({ kind: "sheet", name: "Sheet1" });
      const APP_H = makeHandle({ kind: "app" });
      const getCell = (r, c) => cells.get(`${r},${c}`) ?? { kind: "empty" };
      const setCell = (r, c, v) => cells.set(`${r},${c}`, v);
      const formatAddr = (rg, rowAbs = true, colAbs = true) => {
        const fmt = (r, c) => `${colAbs ? "$" : ""}${numToCol(c)}${rowAbs ? "$" : ""}${r}`;
        return rg.r1 === rg.r2 && rg.c1 === rg.c2 ? fmt(rg.r1, rg.c1) : `${fmt(rg.r1, rg.c1)}:${fmt(rg.r2, rg.c2)}`;
      };
      const host = {
        sessionId: SID,
        roots: ["ActiveSheet", "ActiveWorkbook", "Worksheets", "Sheets", "Application", "Range", "Cells"],
        getRoot(name) {
          const l = name.toLowerCase();
          if (l === "activesheet") { live.add(keyOf(SHEET_H)); return SHEET_H; }
          if (l === "application") { live.add(keyOf(APP_H)); return APP_H; }
          return { err: { kind: "unknown_root", name } };
        },
        invoke(receiver, member, invokeKind, args) {
          const obj = objs.get(receiver.objectId);
          const m = member.toLowerCase();
          if (!obj) return { err: { kind: "stale_handle" } };
          if (obj.kind === "sheet") {
            if (m === "range" && args.length === 1 && args[0].kind === "string") {
              return { kind: "object", handle: makeHandle({ kind: "range", ...parseA1(args[0].value) }) };
            }
            if (m === "cells" && args.length === 2) {
              const r = args[0].value;
              const c = args[1].kind === "string" ? colToNum(args[1].value) : args[1].value;
              if (r < 1 || c < 1) return { err: { kind: "vba", number: 1004, message: "Application-defined or object-defined error" } };
              return { kind: "object", handle: makeHandle({ kind: "range", r1: r, c1: c, r2: r, c2: c }) };
            }
            if (m === "evaluate" && args.length === 1 && args[0].kind === "string") {
              return { kind: "object", handle: makeHandle({ kind: "range", ...parseA1(args[0].value) }) };
            }
          }
          if (obj.kind === "app" && m === "evaluate" && args.length === 1 && args[0].kind === "string") {
            if (args[0].value === "1+2*3") return { kind: "double", value: 7 };
            return { kind: "object", handle: makeHandle({ kind: "range", ...parseA1(args[0].value) }) };
          }
          if (obj.kind === "range") {
            if (m === "value" && invokeKind === INVOKE_KIND.PROPERTY_LET) {
              const val = args[0];
              if (val.kind === "array2d") {
                for (let r = 0; r < val.rows; r++) {
                  for (let c = 0; c < val.cols; c++) {
                    setCell(obj.r1 + r, obj.c1 + c, val.items[r * val.cols + c]);
                  }
                }
              } else {
                for (let r = obj.r1; r <= obj.r2; r++) {
                  for (let c = obj.c1; c <= obj.c2; c++) setCell(r, c, val);
                }
              }
              return { kind: "empty" };
            }
            if (m === "value" && invokeKind === INVOKE_KIND.PROPERTY_GET) {
              if (obj.r1 === obj.r2 && obj.c1 === obj.c2) return getCell(obj.r1, obj.c1);
              const rows = obj.r2 - obj.r1 + 1;
              const cols = obj.c2 - obj.c1 + 1;
              const items = [];
              for (let r = obj.r1; r <= obj.r2; r++) {
                for (let c = obj.c1; c <= obj.c2; c++) items.push(getCell(r, c));
              }
              return { kind: "array2d", rows, cols, lowerRow: 1, lowerCol: 1, items };
            }
            if (m === "row") return { kind: "long", value: obj.r1 };
            if (m === "column") return { kind: "long", value: obj.c1 };
            if (m === "count") return { kind: "long", value: (obj.r2 - obj.r1 + 1) * (obj.c2 - obj.c1 + 1) };
            if (m === "rows") return { kind: "object", handle: makeHandle({ kind: "dim", count: obj.r2 - obj.r1 + 1 }) };
            if (m === "columns") return { kind: "object", handle: makeHandle({ kind: "dim", count: obj.c2 - obj.c1 + 1 }) };
            if (m === "address") {
              const rowAbs = args.length >= 1 && args[0].kind === "bool" ? args[0].value : true;
              const colAbs = args.length >= 2 && args[1].kind === "bool" ? args[1].value : true;
              return { kind: "string", value: formatAddr(obj, rowAbs, colAbs) };
            }
            if (m === "_newenum") {
              const items = [];
              for (let r = obj.r1; r <= obj.r2; r++) {
                for (let c = obj.c1; c <= obj.c2; c++) {
                  items.push({ kind: "object", handle: makeHandle({ kind: "range", r1: r, c1: c, r2: r, c2: c }) });
                }
              }
              return { kind: "array", items };
            }
            if (m === "offset" && args.length === 2) {
              const dr = args[0].value;
              const dc = args[1].value;
              if (obj.r1 + dr < 1 || obj.c1 + dc < 1) {
                return { err: { kind: "vba", number: 1004, message: "Application-defined or object-defined error" } };
              }
              return { kind: "object", handle: makeHandle({ kind: "range", r1: obj.r1 + dr, c1: obj.c1 + dc, r2: obj.r2 + dr, c2: obj.c2 + dc }) };
            }
          }
          if (obj.kind === "dim" && m === "count") return { kind: "long", value: obj.count };
          return { err: { kind: "unknown_member", name: member } };
        },
        releaseHandle(h) {
          live.delete(keyOf(h));
        },
      };
      const opened = vb.openProjectHosted([{ name: "ExcelScenarios.bas", kind: "standard", source: excelSrc }], host, {
        typelibs: TYPELIB.EXCEL,
        sessionId: SID,
      });
      assert.equal(opened.status, STATUS.OK, opened.diagnostics);
      const out = opened.session.call(entry);
      assert.equal(out.status, STATUS.OK, `${entry}: ${out.diagnostics}`);
      assert.equal(opened.session.close(), true);
      live.delete(keyOf(SHEET_H));
      live.delete(keyOf(APP_H));
      assert.equal(live.size, 0, `${entry} leaked handles: ${[...live].join(", ")}`);
      return out.value?.text ?? "";
    };

    assert.equal(runExcelScenario("WriteAndReadCell"), "42;hello;True;3.5;");
    assert.equal(runExcelScenario("RangeValue2DArray"), "1:2x1:2;10,20,30,40;x|8;");
    assert.equal(runExcelScenario("RangeGeometry"), "2,2;12,4,3;$B$2:$D$5;B2:D5;$C$3;");
    assert.equal(runExcelScenario("ForEachRangeOrder"), "A1=1;B1=2;A2=3;B2=4;");
    assert.equal(runExcelScenario("EvaluateAndBracket"), "7;15;15;");
    assert.equal(runExcelScenario("OffsetOutOfBounds"), "err=1004;");
    assert.equal(runExcelScenario("CellsZeroIndexError"), "err=1004;");
    assert.equal(runExcelScenario("EmptyCellCoercion"), "True,0,5,[];");
  }
});

test("Stage 2 WASM TLV: mid-run RaiseEvent/EventDone (BeforeSave Cancel + chained events) and opt-in sandboxed FileSystem", async () => {
  // 1. Mid-run DocumentBeforeSave(Cancel=True) + chained SheetChange -> Workbook_SheetChange over WASM TLV.
  {
    const SID = 2001n;
    const DOC_H = { sessionId: SID, objectId: 1, generation: 1 };
    const APP_H = { sessionId: SID, objectId: 2, generation: 1 };
    const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
    const live = new Set([keyOf(DOC_H)]);
    let savedToDisk = false;
    let eventStage = 0;

    const docSrc = [
      'Attribute VB_Name = "ThisDocument"',
      "Attribute VB_PredeclaredId = True",
      "Public WithEvents App As Word.Application",
      "Private Sub Document_BeforeSave(ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)",
      '  Debug.Print "doc-before-save:" & CStr(Cancel)',
      "  Cancel = True",
      "End Sub",
      "Private Sub App_DocumentBeforeSave(ByVal Doc As Word.Document, ByRef SaveAsUI As Boolean, ByRef Cancel As Boolean)",
      '  Debug.Print "app-before-save:" & CStr(Cancel)',
      "End Sub",
      "Public Sub RunSave()",
      "  Set App = Application",
      "  ActiveDocument.Save",
      '  Debug.Print "after-save"',
      "End Sub",
    ].join("\n");

    const host = {
      sessionId: SID,
      roots: ["ActiveDocument", "ThisDocument", "Application"],
      getRoot(name) {
        const l = name.toLowerCase();
        if (l === "activedocument" || l === "thisdocument") { live.add(keyOf(DOC_H)); return DOC_H; }
        if (l === "application") { live.add(keyOf(APP_H)); return APP_H; }
        return { err: { kind: "unknown_root", name } };
      },
      invoke(receiver, member) {
        if (receiver.objectId === 1 && member.toLowerCase() === "save") {
          eventStage = 1;
          return {
            raise: {
              source: DOC_H,
              eventName: "BeforeSave",
              args: [
                { kind: "bool", value: false },
                { kind: "bool", value: false },
              ],
            },
          };
        }
        return { err: { kind: "unknown_member", name: member } };
      },
      onEventDone(msg) {
        if (eventStage === 1) {
          assert.equal(msg.handlersRun, 1);
          assert.deepEqual(msg.args[1], { kind: "bool", value: true }, "Document_BeforeSave flipped Cancel=True");
          eventStage = 2;
          // Chain a second event while outer Save is still open!
          return {
            raise: {
              source: APP_H,
              eventName: "DocumentBeforeSave",
              args: [
                { kind: "object", handle: DOC_H },
                { kind: "bool", value: false },
                msg.args[1],
              ],
            },
          };
        }
        assert.equal(eventStage, 2);
        assert.equal(msg.handlersRun, 1);
        assert.deepEqual(msg.args[2], { kind: "bool", value: true });
        if (!msg.args[2].value) savedToDisk = true;
        eventStage = 0;
        return { ok: { kind: "empty" } };
      },
      releaseHandle(h) {
        live.delete(keyOf(h));
      },
    };

    const opened = vb.openProjectHosted(
      [{ name: "ThisDocument", kind: "document", source: docSrc }],
      host,
      { typelibs: TYPELIB.WORD, sessionId: SID, docHandles: { ThisDocument: DOC_H } }
    );
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const res = await opened.session.callAsync("ThisDocument.RunSave");
    assert.equal(res.status, STATUS.OK, res.diagnostics);
    assert.equal(res.output, "doc-before-save:False\napp-before-save:True\nafter-save\n");
    assert.equal(savedToDisk, false, "Cancel=True aborted save");
    assert.equal(opened.session.close(), true);
    assert.equal(live.size, 0, "all COM handles drained after chained mid-run events");
  }

  // 2. Opt-in sandboxed virtual FileSystem over WASM TLV (default-deny vs enabled, zero leaked FsHandles).
  const fsSrc = [
    "Public Sub UseFiles()",
    '  Dim f As Integer: f = FreeFile',
    '  Open "C:\\hello.txt" For Output As #f',
    '  Print #f, "from-wasm-fs"',
    "  Close #f",
    "  f = FreeFile",
    '  Open "C:\\hello.txt" For Input As #f',
    "  Dim ln As String",
    "  Line Input #f, ln",
    '  Debug.Print ln & "|" & CStr(LOF(f)) & "|" & CStr(EOF(f))',
    "  Close #f",
    "  On Error Resume Next",
    '  Open "C:\\missing.txt" For Input As #1',
    '  Debug.Print "miss=" & CStr(Err.Number)',
    "  Err.Clear",
    '  Debug.Print "dir=" & LCase$(Dir$("C:\\*.txt"))',
    '  Kill "C:\\hello.txt"',
    '  Debug.Print "after=[" & Dir$("C:\\*.txt") & "]"',
    "End Sub",
    "Public Sub OpenThenShell()",
    '  Open "C:\\leakcheck.txt" For Output As #1',
    '  Print #1, "open"',
    "  On Error Resume Next",
    '  Shell "calc.exe"',
    "End Sub",
  ].join("\n");

  // 2a. Default (no filesystem capability): Open stops with uncatchable VB4001 even under On Error Resume Next.
  {
    const denyHost = { sessionId: 2002n, roots: [], getRoot: () => ({ err: { kind: "denied", message: "no" } }), invoke: () => ({ err: { kind: "denied", message: "no" } }) };
    const opened = vb.openProjectHosted(
      [{ name: "FsMod.bas", kind: "standard", source: "Public Sub TryOpen()\nOn Error Resume Next\nOpen \"C:\\a.txt\" For Output As #1\nDebug.Print \"escaped\"\nEnd Sub\n" }],
      denyHost,
      { sessionId: 2002n }
    );
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const res = opened.session.call("TryOpen");
    assert.equal(res.status, STATUS.LIMIT);
    assert.equal(res.errorCode, "VB4001");
    assert.equal(res.output, "");
    assert.equal(opened.session.close(), true);
  }

  // 2b. Enabled in-memory virtual FS over WASM TLV: full round-trip + Shell policy-stop drains open FsHandles!
  {
    const files = new Map();
    const openHandles = new Map();
    let nextFd = 1;
    const normKey = (p) => p.toLowerCase();
    const fsHost = {
      sessionId: 2003n,
      roots: [],
      getRoot: (name) => ({ err: { kind: "unknown_root", name } }),
      invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
      filesystem: {
        close(h) {
          openHandles.delete(h.id);
        },
        handle(req) {
          switch (req.op) {
            case "open": {
              const k = normKey(req.path);
              if (req.mode === "read" && !files.has(k)) return { kind: "err", error: "not_found" };
              if (req.mode === "write_truncate" || !files.has(k)) files.set(k, new Uint8Array(0));
              const id = nextFd++;
              openHandles.set(id, { key: k, path: req.path });
              return { kind: "handle", handle: { id, generation: 1 } };
            }
            case "close":
              openHandles.delete(req.handle.id);
              return { kind: "unit" };
            case "read_at": {
              const slot = openHandles.get(req.handle.id);
              if (!slot) return { kind: "err", error: "invalid_path" };
              const data = files.get(slot.key) ?? new Uint8Array(0);
              const off = Number(req.offset);
              const len = Number(req.len);
              return { kind: "bytes", data: off >= data.length ? new Uint8Array(0) : data.slice(off, off + len) };
            }
            case "write_at": {
              const slot = openHandles.get(req.handle.id);
              if (!slot) return { kind: "err", error: "invalid_path" };
              const cur = files.get(slot.key) ?? new Uint8Array(0);
              const off = Number(req.offset);
              const end = Math.max(cur.length, off + req.data.length);
              const next = new Uint8Array(end);
              next.set(cur);
              next.set(req.data, off);
              files.set(slot.key, next);
              return { kind: "unit" };
            }
            case "set_length": {
              const slot = openHandles.get(req.handle.id);
              if (!slot) return { kind: "err", error: "invalid_path" };
              const cur = files.get(slot.key) ?? new Uint8Array(0);
              const next = new Uint8Array(Number(req.len));
              next.set(cur.subarray(0, Math.min(cur.length, next.length)));
              files.set(slot.key, next);
              return { kind: "unit" };
            }
            case "metadata": {
              const k = normKey(req.path);
              if (k === "c:\\" || k === "c:") return { kind: "meta", size: 0n, isDir: true, mtimeSerial: 0 };
              const data = files.get(k);
              if (!data) return { kind: "err", error: "not_found" };
              return { kind: "meta", size: BigInt(data.length), isDir: false, mtimeSerial: 45293.0 };
            }
            case "list": {
              const prefix = normKey(req.dirPath).replace(/\\?$/, "\\");
              const entries = [];
              for (const k of files.keys()) {
                if (k.startsWith(prefix)) {
                  const rest = k.slice(prefix.length);
                  if (!rest.includes("\\")) entries.push({ name: rest, isDir: false });
                }
              }
              return { kind: "entries", entries };
            }
            case "remove_file": {
              const k = normKey(req.path);
              if (!files.has(k)) return { kind: "err", error: "not_found" };
              files.delete(k);
              return { kind: "unit" };
            }
            default:
              return { kind: "err", error: "denied", message: `unhandled op ${req.op}` };
          }
        },
      },
    };

    const opened = vb.openProjectHosted([{ name: "FsMod.bas", kind: "standard", source: fsSrc }], fsHost, {
      sessionId: 2003n,
      capabilities: { filesystem: true },
    });
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const res = opened.session.call("UseFiles");
    assert.equal(res.status, STATUS.OK, res.diagnostics);
    assert.equal(res.output, "from-wasm-fs|14|True\nmiss=53\ndir=hello.txt\nafter=[]\n");
    assert.equal(openHandles.size, 0, "all FsHandles closed after UseFiles");

    // Shell still stops with uncatchable VB4001 AND drains the open #1 FsHandle automatically!
    const stopped = opened.session.call("OpenThenShell");
    assert.equal(stopped.status, STATUS.LIMIT);
    assert.equal(stopped.errorCode, "VB4001");
    assert.equal(stopped.ended, true);
    assert.equal(opened.session.close(), true);
    assert.equal(openHandles.size, 0, "open FsHandle drained on Shell policy stop");
  }

  // Mid-run RaiseEvent error + refused-RaiseEvent handle release guarantees.
  {
    const SID = 2004n;
    const APP_H = { sessionId: SID, objectId: 1, generation: 1 };
    const DOC_H = { sessionId: SID, objectId: 2, generation: 1 };
    const EXTRA_H = { sessionId: SID, objectId: 9, generation: 1 };
    const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;

    const src = [
      "Option Explicit",
      "Public WithEvents App As Word.Application",
      "Private Sub App_DocumentBeforeSave(ByVal Doc As Word.Document, ByRef SaveAsUI As Boolean, ByRef Cancel As Boolean)",
      "  Err.Raise 1234, , \"boom in handler\"",
      "End Sub",
      "Public Sub RunWithOuterOnError()",
      "  On Error GoTo OuterCaught",
      "  Set App = Application",
      "  ActiveDocument.Save",
      "  Debug.Print \"after-save\"",
      "  Exit Sub",
      "OuterCaught:",
      "  Debug.Print \"outer-caught\"",
      "End Sub",
      "Public Sub Ping()",
      "  Debug.Print \"pong\"",
      "End Sub",
    ].join("\n");

    const live = new Set();
    let mode = "unhandled";
    let sawEventDone = false;
    const host = {
      sessionId: SID,
      roots: ["Application", "ActiveDocument", "ThisDocument"],
      getRoot(name) {
        const l = name.toLowerCase();
        if (l === "application") { live.add(keyOf(APP_H)); return APP_H; }
        if (l === "activedocument" || l === "thisdocument") { live.add(keyOf(DOC_H)); return DOC_H; }
        return { err: { kind: "unknown_root", name } };
      },
      invoke(_recv, member) {
        if (member.toLowerCase() === "save") {
          live.add(keyOf(EXTRA_H));
          if (mode === "unhandled") {
            return {
              raise: {
                source: APP_H,
                eventName: "DocumentBeforeSave",
                args: [
                  { kind: "object", handle: EXTRA_H },
                  { kind: "bool", value: false },
                  { kind: "bool", value: false },
                ],
              },
            };
          }
          // Too few required arguments (1 instead of 3) -> refused with VBA Err 449; EXTRA_H must still be released!
          return {
            raise: {
              source: APP_H,
              eventName: "DocumentBeforeSave",
              args: [
                { kind: "object", handle: EXTRA_H },
              ],
            },
          };
        }
        return { err: { kind: "unknown_member", name: member } };
      },
      onEventDone() {
        sawEventDone = true;
        return { ok: { kind: "empty" } };
      },
      releaseHandle(h) {
        const k = keyOf(h);
        assert.equal(live.has(k), true, `double-released handle ${k}`);
        live.delete(k);
      },
    };

    live.add(keyOf(DOC_H));
    const opened = vb.openProjectHosted(
      [{ name: "ThisDocument", kind: "document", hostType: "Word.Document", source: src }],
      host,
      { typelibs: TYPELIB.WORD, sessionId: SID, docHandles: { ThisDocument: DOC_H } },
    );
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);

    // 1. Unhandled VBA error in mid-run handler -> Finished (STATUS_VBA_ERROR, ended=false), never EventDone, never OuterCaught.
    mode = "unhandled";
    const r1 = opened.session.call("ThisDocument.RunWithOuterOnError");
    assert.equal(r1.status, STATUS.VBA_ERROR);
    assert.equal(r1.vbaErrorNumber, 1234);
    assert.equal(r1.ended, false);
    assert.equal(r1.output, "");
    assert.equal(sawEventDone, false);
    assert.equal(live.has(keyOf(EXTRA_H)), false, "EXTRA_H freed on unhandled handler error");

    // Session stays alive and callable after handler VBA error.
    const rPing = opened.session.call("ThisDocument.Ping");
    assert.equal(rPing.status, STATUS.OK, rPing.diagnostics);
    assert.equal(rPing.output, "pong\n");

    // 2. Refused RaiseEvent (Err 449 missing required args) frees EXTRA_H exactly once (no double-release on next call or close).
    mode = "refused_arity";
    const r2 = opened.session.call("ThisDocument.RunWithOuterOnError");
    assert.equal(r2.status, STATUS.VBA_ERROR);
    assert.equal(r2.vbaErrorNumber, 449);
    assert.equal(r2.ended, false);
    assert.equal(sawEventDone, false);
    assert.equal(live.has(keyOf(EXTRA_H)), false, "EXTRA_H freed on refused RaiseEvent");

    const rPing2 = opened.session.call("ThisDocument.Ping");
    assert.equal(rPing2.status, STATUS.OK, rPing2.diagnostics);
    assert.equal(rPing2.output, "pong\n");

    assert.equal(opened.session.close(), true);
    assert.equal(live.size, 0, "all handles freed on close");
  }
});

const WORD_EMPTY_DOC_DOCM = Buffer.from(
  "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",
  "base64"
);

test("openOfficeHosted accepts docHandles for empty ThisDocument, frees handle once on close, and rejects unknown roots with VB2134", () => {
  const SID = 919n;
  const DOC_H = { sessionId: SID, objectId: 1, generation: 1 };
  const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
  const live = new Set([keyOf(DOC_H)]);
  let releaseCount = 0;

  const host = {
    sessionId: SID,
    roots: ["ActiveDocument", "ThisDocument", "Application", "Selection"],
    getRoot(name) {
      const low = name.toLowerCase();
      if (low === "thisdocument" || low === "activedocument") {
        return DOC_H;
      }
      return { err: { kind: "unknown_root", name } };
    },
    invoke(receiver, member) {
      if (receiver.objectId === 1 && member.toLowerCase() === "name") {
        return { kind: "string", value: "EmptyDoc.docm" };
      }
      return { err: { kind: "unknown_member", name: member } };
    },
    releaseHandle(h) {
      const k = keyOf(h);
      assert.equal(live.has(k), true, `double-released handle ${k}`);
      live.delete(k);
      releaseCount += 1;
    },
  };

  // Unknown root still fails with VB2134.
  const bad = vb.openOfficeHosted(WORD_EMPTY_DOC_DOCM, host, {
    typelibs: TYPELIB.WORD,
    sessionId: SID,
    docHandles: { NoSuchModule: DOC_H },
  });
  assert.equal(bad.status, STATUS.INVALID);
  assert.match(bad.diagnostics, /VB2134/);

  // Empty ThisDocument accepts docHandles cleanly.
  const opened = vb.openOfficeHosted(WORD_EMPTY_DOC_DOCM, host, {
    typelibs: TYPELIB.WORD,
    sessionId: SID,
    docHandles: { ThisDocument: DOC_H },
  });
  assert.equal(opened.status, STATUS.OK, opened.diagnostics);
  const sess = opened.session;

  assert.equal(sess.hasListener(DOC_H, "Open"), false);
  const res = sess.call("Mod1.CheckDoc");
  assert.equal(res.status, STATUS.OK, res.diagnostics);
  assert.equal(res.output, "EmptyDoc.docm|True\n");
  assert.equal(releaseCount, 0, "pinned empty ThisDocument handle stays live while session is open");

  assert.equal(sess.close(), true);
  assert.equal(releaseCount, 1, "empty ThisDocument handle freed exactly once on close");
  assert.equal(live.size, 0, "zero handles leaked after close");
});

test("Stage 2 WASM TLV: all 45 Excel 7.1 FileIoScenarios.bas match Microsoft Excel byte-for-byte with 0 leaked FsHandles", () => {
  const bas = repo("tests/host/fileio/FileIoScenarios.bas").toString("utf8");
  const obs = JSON.parse(repo("tests/host/observations/fileio-win64-excel-en-SG.json").toString("utf8"));

  const dirs = new Set(["c:"]);
  const dirNames = new Map([["c:", "C:"]]);
  const files = new Map();
  const openHandles = new Map();
  let nextFd = 1;

  const normParts = (raw) => {
    const clean = raw.replace(/\//g, "\\").replace(/\\+$/, "");
    const idx = clean.lastIndexOf("\\");
    if (idx < 0) return { parent: "", name: clean, key: clean.toLowerCase() };
    return {
      parent: clean.slice(0, idx).toLowerCase(),
      name: clean.slice(idx + 1),
      key: clean.toLowerCase(),
    };
  };
  const isOpen = (key) => {
    for (const h of openHandles.values()) if (h.key === key) return true;
    return false;
  };

  const memFs = {
    close(h) {
      openHandles.delete(h.id);
    },
    handle(req) {
      switch (req.op) {
        case "open": {
          const { parent, name, key } = normParts(req.path);
          if (dirs.has(key)) return { kind: "err", error: "is_directory" };
          if (parent && !dirs.has(parent)) return { kind: "err", error: "path_not_found" };
          const existing = files.get(key);
          if (req.mode === "read") {
            if (!existing) return { kind: "err", error: "not_found" };
          } else {
            if (existing && existing.readOnly) return { kind: "err", error: "permission_denied" };
            if (req.mode === "write_truncate" || !existing) {
              files.set(key, {
                name,
                data: new Uint8Array(0),
                readOnly: false,
                hidden: false,
                system: false,
                archive: true,
                mtimeSerial: 45293.0,
              });
            }
          }
          const id = nextFd++;
          openHandles.set(id, { key });
          return { kind: "handle", handle: { id, generation: 1 } };
        }
        case "close":
          openHandles.delete(req.handle.id);
          return { kind: "unit" };
        case "read_at": {
          const slot = openHandles.get(req.handle.id);
          if (!slot) return { kind: "err", error: "invalid_path" };
          const entry = files.get(slot.key);
          if (!entry) return { kind: "err", error: "not_found" };
          const off = Number(req.offset);
          const len = Number(req.len);
          return {
            kind: "bytes",
            data: off >= entry.data.length ? new Uint8Array(0) : entry.data.slice(off, off + len),
          };
        }
        case "write_at": {
          const slot = openHandles.get(req.handle.id);
          if (!slot) return { kind: "err", error: "invalid_path" };
          const entry = files.get(slot.key);
          if (!entry) return { kind: "err", error: "not_found" };
          const off = Number(req.offset);
          const end = Math.max(entry.data.length, off + req.data.length);
          const next = new Uint8Array(end);
          next.set(entry.data);
          next.set(req.data, off);
          entry.data = next;
          return { kind: "unit" };
        }
        case "set_length": {
          const slot = openHandles.get(req.handle.id);
          if (!slot) return { kind: "err", error: "invalid_path" };
          const entry = files.get(slot.key);
          if (!entry) return { kind: "err", error: "not_found" };
          const next = new Uint8Array(Number(req.len));
          next.set(entry.data.subarray(0, Math.min(entry.data.length, next.length)));
          entry.data = next;
          return { kind: "unit" };
        }
        case "metadata": {
          const { key } = normParts(req.path);
          if (dirs.has(key)) {
            return { kind: "meta", size: 0n, isDir: true, readOnly: false, hidden: false, system: false, archive: false, mtimeSerial: 45293.0 };
          }
          const entry = files.get(key);
          if (!entry) return { kind: "err", error: "not_found" };
          return {
            kind: "meta",
            size: BigInt(entry.data.length),
            isDir: false,
            readOnly: entry.readOnly,
            hidden: entry.hidden,
            system: entry.system,
            archive: entry.archive,
            mtimeSerial: entry.mtimeSerial,
          };
        }
        case "list": {
          const { key } = normParts(req.dirPath);
          if (!dirs.has(key)) return { kind: "err", error: "path_not_found" };
          const prefix = key + "\\";
          const entries = [];
          for (const d of dirs) {
            if (d.startsWith(prefix)) {
              const rest = d.slice(prefix.length);
              if (rest && !rest.includes("\\")) entries.push({ name: dirNames.get(d) || rest, isDir: true });
            }
          }
          for (const [fk, entry] of files.entries()) {
            if (fk.startsWith(prefix)) {
              const rest = fk.slice(prefix.length);
              if (rest && !rest.includes("\\")) {
                entries.push({
                  name: entry.name,
                  isDir: false,
                  readOnly: entry.readOnly,
                  hidden: entry.hidden,
                  system: entry.system,
                  archive: entry.archive,
                });
              }
            }
          }
          entries.sort((a, b) => a.name.toLowerCase().localeCompare(b.name.toLowerCase()));
          return { kind: "entries", entries };
        }
        case "create_folder": {
          const { parent, name, key } = normParts(req.path);
          if (dirs.has(key) || files.has(key)) return { kind: "err", error: "already_exists" };
          if (parent && !dirs.has(parent)) return { kind: "err", error: "path_not_found" };
          dirs.add(key);
          dirNames.set(key, name);
          return { kind: "unit" };
        }
        case "remove_folder": {
          const { key } = normParts(req.path);
          if (!dirs.has(key)) return { kind: "err", error: "path_not_found" };
          const prefix = key + "\\";
          for (const d of dirs) if (d.startsWith(prefix)) return { kind: "err", error: "not_empty" };
          for (const fk of files.keys()) if (fk.startsWith(prefix)) return { kind: "err", error: "not_empty" };
          dirs.delete(key);
          dirNames.delete(key);
          return { kind: "unit" };
        }
        case "remove_file": {
          const { key } = normParts(req.path);
          if (dirs.has(key)) return { kind: "err", error: "is_directory" };
          if (!files.has(key)) return { kind: "err", error: "not_found" };
          if (isOpen(key)) return { kind: "err", error: "permission_denied" };
          files.delete(key);
          return { kind: "unit" };
        }
        case "rename": {
          const oldP = normParts(req.oldPath);
          const newP = normParts(req.newPath);
          if (files.has(newP.key) || dirs.has(newP.key)) return { kind: "err", error: "already_exists" };
          if (newP.parent && !dirs.has(newP.parent)) return { kind: "err", error: "path_not_found" };
          const entry = files.get(oldP.key);
          if (!entry) return { kind: "err", error: "not_found" };
          if (isOpen(oldP.key)) return { kind: "err", error: "permission_denied" };
          files.delete(oldP.key);
          entry.name = newP.name;
          files.set(newP.key, entry);
          return { kind: "unit" };
        }
        case "set_attributes": {
          const { key } = normParts(req.path);
          const entry = files.get(key);
          if (!entry) return { kind: "err", error: "not_found" };
          entry.readOnly = (req.attrs & 1) !== 0;
          entry.hidden = (req.attrs & 2) !== 0;
          entry.system = (req.attrs & 4) !== 0;
          entry.archive = (req.attrs & 32) !== 0;
          return { kind: "unit" };
        }
        default:
          return { kind: "err", error: "denied", message: `unknown op ${req.op}` };
      }
    },
  };

  const host = {
    sessionId: 7777n,
    roots: [],
    getRoot: (name) => ({ err: { kind: "unknown_root", name } }),
    invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
    filesystem: memFs,
  };
  const runner = [
    'Attribute VB_Name = "Runner"',
    "Option Explicit",
    "Public Sub Main()",
    '  MkDir "C:\\root"',
    '  Debug.Print FileIoScenarios.RunAll("C:\\root")',
    "End Sub",
  ].join("\n");

  const opened = vb.openProjectHosted(
    [
      { name: "FileIoScenarios.bas", kind: "standard", source: bas },
      { name: "Runner.bas", kind: "standard", source: runner },
    ],
    host,
    { sessionId: 7777n, capabilities: { filesystem: true }, limits: { maxInstructions: 5_000_000, maxHostRequests: 20_000 } }
  );
  assert.equal(opened.status, STATUS.OK, opened.diagnostics);
  const res = opened.session.call("Runner.Main");
  assert.equal(res.status, STATUS.OK, res.diagnostics);
  assert.equal(opened.session.close(), true);
  assert.equal(openHandles.size, 0, "zero leaked FsHandles after all 18 Excel File I/O scenarios");

  const got = {};
  for (const line of res.output.replace(/\r\n/g, "\n").split("\n")) {
    if (!line) continue;
    const idx = line.indexOf("=");
    if (idx >= 0) got[line.slice(0, idx)] = line.slice(idx + 1);
  }
  const expected = obs.scenarios;
  assert.equal(Object.keys(got).length, Object.keys(expected).length);
  for (const [name, want] of Object.entries(expected)) {
    assert.equal(got[name], want, `WASM File I/O mismatch on ${name}`);
  }
});

test("Stage 2 WASM TLV: interleaved FileRequest inside mid-run RaiseEvent + nested VB4001 drains outer & inner handles", () => {
  const SID = 8102n;
  const APP_H = { sessionId: SID, objectId: 1, generation: 1 };
  const DOC_H = { sessionId: SID, objectId: 2, generation: 1 };
  const keyOf = (h) => `${h.sessionId}:${h.objectId}:${h.generation}`;
  const live = new Set();
  const files = new Map();
  const openHandles = new Map();
  let nextFd = 1;
  let cancelObserved = null;

  const fsState = {
    close(h) {
      openHandles.delete(h.id);
    },
    handle(req) {
      const k = (req.path || "").toLowerCase();
      switch (req.op) {
        case "open": {
          if (req.mode === "read" && !files.has(k)) return { kind: "err", error: "not_found" };
          if (req.mode === "write_truncate" || !files.has(k)) files.set(k, new Uint8Array(0));
          const id = nextFd++;
          openHandles.set(id, k);
          return { kind: "handle", handle: { id, generation: 1 } };
        }
        case "close":
          openHandles.delete(req.handle.id);
          return { kind: "unit" };
        case "read_at": {
          const fk = openHandles.get(req.handle.id);
          const data = files.get(fk) || new Uint8Array(0);
          const off = Number(req.offset);
          const len = Number(req.len);
          return { kind: "bytes", data: off >= data.length ? new Uint8Array(0) : data.slice(off, off + len) };
        }
        case "write_at": {
          const fk = openHandles.get(req.handle.id);
          const cur = files.get(fk) || new Uint8Array(0);
          const off = Number(req.offset);
          const next = new Uint8Array(Math.max(cur.length, off + req.data.length));
          next.set(cur);
          next.set(req.data, off);
          files.set(fk, next);
          return { kind: "unit" };
        }
        case "metadata": {
          if (k === "c:\\" || k === "c:") return { kind: "meta", size: 0n, isDir: true, mtimeSerial: 0 };
          const d = files.get(k);
          if (!d) return { kind: "err", error: "not_found" };
          return { kind: "meta", size: BigInt(d.length), isDir: false, mtimeSerial: 45293.0 };
        }
        default:
          return { kind: "err", error: "denied", message: req.op };
      }
    },
  };

  const clsSrc = [
    'Attribute VB_Name = "Watcher"',
    "Option Explicit",
    "Public WithEvents App As Word.Application",
    "Public DoShell As Boolean",
    "Private Sub App_DocumentBeforeSave(ByVal Doc As Word.Document, ByRef SaveAsUI As Boolean, ByRef Cancel As Boolean)",
    "  Dim f2 As Integer: f2 = FreeFile",
    '  Open "C:\\ev.log" For Output As #f2',
    '  Print #f2, "before-save-f=" & CStr(f2)',
    "  If DoShell Then",
    "    On Error Resume Next",
    '    Shell "calc.exe"',
    "  End If",
    "  Close #f2",
    "  Cancel = True",
    "End Sub",
  ].join("\n");

  const modSrc = [
    'Attribute VB_Name = "Runner"',
    "Option Explicit",
    "Public Sub RunInterleaved()",
    "  Dim w As New Watcher",
    "  Set w.App = Application",
    "  Dim f1 As Integer: f1 = FreeFile",
    '  Open "C:\\outer.log" For Output As #f1',
    '  Print #f1, "line1"',
    "  ActiveDocument.Save",
    '  Print #f1, "line2"',
    "  Close #f1",
    "  Dim s1 As String, s2 As String, s3 As String",
    '  Open "C:\\outer.log" For Input As #1: Line Input #1, s1: Line Input #1, s2: Close #1',
    '  Open "C:\\ev.log" For Input As #1: Line Input #1, s3: Close #1',
    '  Debug.Print s1 & "|" & s2 & "|" & s3',
    "End Sub",
    "Public Sub RunPolicyStopInsideEvent()",
    "  Dim w As New Watcher",
    "  w.DoShell = True",
    "  Set w.App = Application",
    '  Open "C:\\outer2.log" For Output As #1',
    '  Print #1, "holding"',
    "  ActiveDocument.Save",
    "End Sub",
  ].join("\n");

  const host = {
    sessionId: SID,
    roots: ["Application", "ActiveDocument"],
    getRoot(name) {
      const l = name.toLowerCase();
      if (l === "application") {
        live.add(keyOf(APP_H));
        return APP_H;
      }
      if (l === "activedocument") {
        live.add(keyOf(DOC_H));
        return DOC_H;
      }
      return { err: { kind: "unknown_root", name } };
    },
    invoke(recv, member) {
      if (recv.objectId === 2 && member.toLowerCase() === "save") {
        return {
          raise: {
            source: APP_H,
            eventName: "DocumentBeforeSave",
            args: [
              { kind: "object", handle: DOC_H },
              { kind: "bool", value: false },
              { kind: "bool", value: false },
            ],
          },
        };
      }
      return { err: { kind: "unknown_member", name: member } };
    },
    onEventDone(msg) {
      cancelObserved = msg.args[2]?.value;
      return { ok: { kind: "empty" } };
    },
    releaseHandle(h) {
      live.delete(keyOf(h));
    },
    filesystem: fsState,
  };

  const opened = vb.openProjectHosted(
    [
      { name: "Watcher.cls", kind: "class", source: clsSrc },
      { name: "Runner.bas", kind: "standard", source: modSrc },
    ],
    host,
    { sessionId: SID, typelibs: TYPELIB.WORD, capabilities: { filesystem: true } }
  );
  assert.equal(opened.status, STATUS.OK, opened.diagnostics);

  const r1 = opened.session.call("Runner.RunInterleaved");
  assert.equal(r1.status, STATUS.OK, r1.diagnostics);
  assert.equal(r1.output.trim(), "line1|line2|before-save-f=2");
  assert.equal(cancelObserved, true);
  assert.equal(openHandles.size, 0, "zero open FsHandles after interleaved call");

  const r2 = opened.session.call("Runner.RunPolicyStopInsideEvent");
  assert.equal(r2.status, STATUS.LIMIT);
  assert.equal(r2.errorCode, "VB4001");
  assert.equal(r2.ended, true);
  assert.equal(opened.session.close(), true);
  assert.equal(openHandles.size, 0, "outer #1 and inner #2 FsHandles drained on nested VB4001");
  assert.equal(live.size, 0, "all COM HostHandles drained on nested VB4001");
});

test("audit d965dfe regressions: explicit filesystem consent, BOM, u32/error bounds, hasListener paused, releaseAll isolation, and protocol guards", () => {
  // 1. Providing host.filesystem WITHOUT explicit options.capabilities.filesystem === true stays deny-only VB4001.
  const openSrc = `
Sub Main()
  Open "C:\\a.txt" For Output As #1
End Sub
`;
  let fsCalled = false;
  const hostWithFs = {
    sessionId: 901n,
    roots: [],
    getRoot() { return { err: { kind: "denied", message: "no" } }; },
    invoke() { return { err: { kind: "denied", message: "no" } }; },
    filesystem: {
      handle() { fsCalled = true; return { kind: "err", error: "denied", message: "no" }; },
      close() {},
    },
  };
  const deniedOpen = vb.openProjectHosted([{ name: "M.bas", kind: "standard", source: openSrc }], hostWithFs, { sessionId: 901n });
  assert.equal(deniedOpen.status, STATUS.OK, deniedOpen.diagnostics);
  const deniedRun = deniedOpen.session.call("Main");
  assert.equal(deniedRun.status, STATUS.LIMIT);
  assert.equal(deniedRun.errorCode, "VB4001");
  assert.equal(fsCalled, false, "filesystem callback must never be invoked without explicit capabilities.filesystem === true");
  assert.equal(deniedOpen.session.close(), true);

  // 2. Non-boolean capabilities.filesystem (e.g. "false") throws TypeError instead of coercing truthy.
  assert.throws(
    () => vb.openProjectHosted([{ name: "M.bas", kind: "standard", source: openSrc }], hostWithFs, { sessionId: 901n, capabilities: { filesystem: "false" } }),
    TypeError,
  );

  // 3. Out-of-range u32 handle fields and reserved CVErr(-2147352572) throw RangeError.
  assert.throws(
    () => encodeHostReply({ ok: { kind: "object", handle: { sessionId: 1n, objectId: 0x1_0000_0000, generation: 1 } } }),
    RangeError,
  );
  assert.throws(
    () => encodeHostReply({ ok: { kind: "error", code: -2147352572 } }),
    RangeError,
  );

  // 4. Leading UTF-8 BOM (\uFEFF) is preserved verbatim across TLV strings.
  const bomSrc = `
Sub Main()
  Dim s As String
  s = Root.Echo(ChrW(&HFEFF) & "abc")
  Debug.Print Len(s); "|"; AscW(Left$(s, 1))
End Sub
`;
  const bomHost = {
    sessionId: 902n,
    roots: ["Root"],
    getRoot() { return { sessionId: 902n, objectId: 1, generation: 1 }; },
    invoke(_recv, _mem, _kind, args) {
      assert.equal(args[0].kind, "string");
      assert.equal(args[0].value, "\uFEFFabc");
      return { ok: { kind: "string", value: args[0].value } };
    },
  };
  const bomOpened = vb.openProjectHosted([{ name: "M.bas", kind: "standard", source: bomSrc }], bomHost, { sessionId: 902n });
  assert.equal(bomOpened.status, STATUS.OK, bomOpened.diagnostics);
  const bomRes = bomOpened.session.call("Main");
  assert.equal(bomRes.status, STATUS.OK, bomRes.diagnostics);
  assert.equal(bomRes.output.trim(), "4|-257");
  assert.equal(bomOpened.session.close(), true);

  // 5. hasListener returns true while paused mid-run, AND raising without onEventDone reports an error cleanly.
  const docSrc = `
Sub Document_Open()
  Debug.Print "doc-open"
End Sub
`;
  const mainSrc = `
Sub Main()
  Dim x
  x = ThisDocument.Trigger()
End Sub
`;
  const docH = { sessionId: 903n, objectId: 1, generation: 1 };
  let pausedHasListener = false;
  let sessionRef = null;
  const pausedHost = {
    sessionId: 903n,
    roots: ["ThisDocument"],
    getRoot() { return docH; },
    invoke() {
      pausedHasListener = sessionRef.hasListener(docH, "Open");
      return { raise: { source: docH, eventName: "Open", args: [] } };
    },
  };
  const pausedOpened = vb.openProjectHosted(
    [
      { name: "ThisDocument", kind: "document", source: docSrc },
      { name: "Mod1.bas", kind: "standard", source: mainSrc },
    ],
    pausedHost,
    { sessionId: 903n, typelibs: TYPELIB.WORD, docHandles: { ThisDocument: docH } },
  );
  assert.equal(pausedOpened.status, STATUS.OK, pausedOpened.diagnostics);
  sessionRef = pausedOpened.session;
  const pausedRun = pausedOpened.session.call("Mod1.Main");
  assert.equal(pausedHasListener, true, "hasListener must return true while paused mid-run");
  assert.equal(pausedRun.status, STATUS.UNSUPPORTED, "raising without onEventDone must report VB4003 instead of silently returning Empty");
  assert.equal(pausedRun.errorCode, "VB4003");
  assert.equal(pausedOpened.session.close(), true);

  // 6. Throwing releaseHandle still drains remaining host handles AND fsFreed handles before rethrowing.
  const fsLeakSrc = `
Sub Main()
  Open "C:\\z.txt" For Output As #1
  Dim x
  x = Root.Fail()
End Sub
`;
  const closedFs = [];
  const releasedHosts = [];
  const throwingHost = {
    sessionId: 904n,
    roots: ["Root"],
    getRoot() { return { sessionId: 904n, objectId: 1, generation: 1 }; },
    invoke() { return { err: { kind: "denied", message: "stop" } }; },
    releaseHandle(h) {
      releasedHosts.push(h.objectId);
      throw new Error("releaseHandle boom");
    },
    filesystem: {
      handle(msg) {
        if (msg.op === "open") return { kind: "handle", handle: { id: 55, generation: 1 } };
        return { kind: "unit" };
      },
      close(fh) { closedFs.push(fh.id); },
    },
  };
  const throwOpened = vb.openProjectHosted(
    [{ name: "M.bas", kind: "standard", source: fsLeakSrc }],
    throwingHost,
    { sessionId: 904n, capabilities: { filesystem: true } },
  );
  assert.equal(throwOpened.status, STATUS.OK, throwOpened.diagnostics);
  assert.throws(() => throwOpened.session.call("Main"), /releaseHandle boom/);
  assert.deepEqual(releasedHosts, [1]);
  assert.deepEqual(closedFs, [55], "fsFreed handle must still be closed even if releaseHandle throws");
  assert.equal(throwOpened.session.close(), true);
});

test("audit 0986391 regressions: throwing releaseHandle unwinds step & delivers Close, async missing onEventDone, attachHost after end, foreign beginEvent, and deterministic handle fuzz", async () => {
  // 1. releaseHandle throwing on a mid-call FileRequest.Close STILL closes the FsHandle
  //    AND unwinds the WASM step so the session is NOT wedged in "session is in use".
  for (const mode of ["sync", "async"]) {
    const src = [
      "Sub Main()",
      '  Open "C:\\a.txt" For Output As #1',
      "  Dim o As Object",
      "  Set o = Root",
      "  Set o = Nothing",
      "  Close #1",
      "End Sub",
      "Sub Ping()",
      '  Debug.Print "ok"',
      "End Sub",
    ].join("\n");
    const closedFs = [];
    const released = [];
    const host = {
      sessionId: 910n,
      roots: ["Root"],
      getRoot() {
        const h = { sessionId: 910n, objectId: 7, generation: 1 };
        return mode === "async" ? Promise.resolve(h) : h;
      },
      invoke() {
        return { err: { kind: "denied", message: "no" } };
      },
      releaseHandle(h) {
        released.push(h.objectId);
        throw new Error("mid-step release boom");
      },
      filesystem: {
        handle(msg) {
          if (msg.op === "open") {
            const r = { kind: "handle", handle: { id: 88, generation: 1 } };
            return mode === "async" ? Promise.resolve(r) : r;
          }
          if (msg.op === "close") {
            closedFs.push(msg.handle.id);
            return mode === "async" ? Promise.resolve({ kind: "unit" }) : { kind: "unit" };
          }
          return { kind: "unit" };
        },
        close(fh) {
          closedFs.push(fh.id);
        },
      },
    };
    const opened = vb.openProjectHosted([{ name: "M.bas", kind: "standard", source: src }], host, {
      sessionId: 910n,
      capabilities: { filesystem: true },
    });
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    if (mode === "async") {
      await assert.rejects(() => opened.session.callAsync("Main"), /mid-step release boom/);
    } else {
      assert.throws(() => opened.session.call("Main"), /mid-step release boom/);
    }
    assert.deepEqual(released, [7]);
    assert.ok(closedFs.includes(88), `in-flight FsHandle 88 must be closed even when releaseHandle throws (${mode})`);
    // Session must NOT be stuck with "session is in use" — subsequent call returns cleanly (VB5005 ended).
    const next = mode === "async" ? await opened.session.callAsync("Ping") : opened.session.call("Ping");
    assert.equal(next.status, STATUS.LIMIT);
    assert.match(next.diagnostics, /VB5005/);
    // attachHost on an ended session returns VB5005.
    const att = opened.session.attachHost("ThisDocument", { sessionId: 910n, objectId: 1, generation: 1 });
    assert.equal(att.status, STATUS.LIMIT);
    assert.match(att.diagnostics, /VB5005/);
    assert.equal(opened.session.close(), true);
  }

  // 2. callAsync without onEventDone refuses { raise } with VB4003 (identical to sync call).
  {
    const docSrc = "Sub Document_Open()\n  Debug.Print \"open\"\nEnd Sub\n";
    const mainSrc = "Sub Main()\n  Dim x\n  x = ThisDocument.Trigger()\nEnd Sub\n";
    const docH = { sessionId: 911n, objectId: 1, generation: 1 };
    const asyncHost = {
      sessionId: 911n,
      roots: ["ThisDocument"],
      getRoot() { return Promise.resolve(docH); },
      invoke() { return Promise.resolve({ raise: { source: docH, eventName: "Open", args: [] } }); },
    };
    const opened = vb.openProjectHosted(
      [
        { name: "ThisDocument", kind: "document", source: docSrc },
        { name: "Mod1.bas", kind: "standard", source: mainSrc },
      ],
      asyncHost,
      { sessionId: 911n, typelibs: TYPELIB.WORD, docHandles: { ThisDocument: docH } },
    );
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const res = await opened.session.callAsync("Mod1.Main");
    assert.equal(res.status, STATUS.UNSUPPORTED);
    assert.equal(res.errorCode, "VB4003");
    assert.equal(opened.session.close(), true);
  }

  // 3. foreign idle beginEvent source (wrong sessionId) fails VB4002 and releases arg handles.
  {
    const docSrc = "Sub Document_Open(ByVal arg As Object)\nEnd Sub\n";
    const docH = { sessionId: 912n, objectId: 1, generation: 1 };
    const argH = { sessionId: 912n, objectId: 9, generation: 1 };
    const foreignH = { sessionId: 999999n, objectId: 1, generation: 1 };
    const freed = [];
    const host = {
      sessionId: 912n,
      roots: ["ThisDocument"],
      getRoot() { return docH; },
      invoke() { return { err: { kind: "denied", message: "no" } }; },
      releaseHandle(h) { freed.push(`${h.sessionId}:${h.objectId}`); },
    };
    const opened = vb.openProjectHosted(
      [{ name: "ThisDocument", kind: "document", source: docSrc }],
      host,
      { sessionId: 912n, typelibs: TYPELIB.WORD, docHandles: { ThisDocument: docH } },
    );
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const badEv = opened.session.raiseEvent(foreignH, "Open", [{ kind: "object", handle: argH }]);
    assert.equal(badEv.status, STATUS.LIMIT);
    assert.equal(badEv.errorCode, "VB4002");
    assert.ok(freed.includes("912:9"), "arg handle from rejected foreign raiseEvent must be released");
    assert.equal(opened.session.close(), true);
    assert.ok(freed.includes("912:1"), "document handle released on close");
  }

  // 4. Deterministic handle-ownership fuzzer (250 sessions, strict live/double-release/use-after-release assertions).
  {
    const docSrc = [
      "Sub Document_Ev(ByRef x As Variant)",
      "  Dim o As Object",
      "  Set o = ThisDocument.Child()",
      "  x = 42",
      "End Sub",
    ].join("\n");
    const modSrc = [
      "Public Kept As Object",
      "Sub StepRun(ByVal mode As Long)",
      "  Dim a As Object, b As Object",
      "  Set a = ThisDocument.Child()",
      "  If mode = 1 Then Set Kept = a",
      "  If mode = 2 Then Set Kept = Nothing",
      "  Set b = ThisDocument.Child()",
      "End Sub",
    ].join("\n");
    let seed = 0x51a7c0de >>> 0;
    const rng = () => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed;
    };
    for (let s = 0; s < 250; s++) {
      const sid = BigInt(10_000 + s);
      let nextOid = 2;
      const docH = { sessionId: sid, objectId: 1, generation: 1 };
      const live = new Set(["1"]);
      const seenEver = new Set(["1"]);
      const host = {
        sessionId: sid,
        roots: ["ThisDocument"],
        getRoot() {
          live.add("1");
          return docH;
        },
        invoke(recv, member) {
          assert.ok(live.has(String(recv.objectId)), `use-after-release of objectId=${recv.objectId} in fuzz session ${s}`);
          const pick = rng() % 6;
          if (pick === 0) {
            const oid = nextOid++;
            live.add(String(oid));
            seenEver.add(String(oid));
            return { kind: "object", handle: { sessionId: sid, objectId: oid, generation: 1 } };
          }
          if (pick === 1) {
            return { err: { kind: "vba", number: 5, message: "boom" } };
          }
          if (pick === 2) {
            return { err: { kind: "denied", message: "stop" } };
          }
          if (pick === 3 && member.toLowerCase() === "child") {
            const oid = nextOid++;
            live.add(String(oid));
            seenEver.add(String(oid));
            return {
              raise: {
                source: docH,
                eventName: "Ev",
                args: [{ kind: "object", handle: { sessionId: sid, objectId: oid, generation: 1 } }],
              },
            };
          }
          return { kind: "object", handle: docH };
        },
        onEventDone() {
          return { ok: { kind: "object", handle: docH } };
        },
        releaseHandle(h) {
          const k = String(h.objectId);
          assert.ok(live.has(k), `double or unknown release of objectId=${k} in fuzz session ${s}`);
          live.delete(k);
        },
      };
      const opened = vb.openProjectHosted(
        [
          { name: "ThisDocument", kind: "document", source: docSrc },
          { name: "Mod1.bas", kind: "standard", source: modSrc },
        ],
        host,
        { sessionId: sid, typelibs: TYPELIB.WORD, docHandles: { ThisDocument: docH } },
      );
      assert.equal(opened.status, STATUS.OK, opened.diagnostics);
      for (let step = 0; step < 4; step++) {
        const op = rng() % 3;
        if (op === 0) {
          opened.session.call("Mod1.StepRun", rng() % 3);
        } else if (op === 1) {
          const oid = nextOid++;
          live.add(String(oid));
          seenEver.add(String(oid));
          opened.session.raiseEvent(docH, "Ev", [{ kind: "object", handle: { sessionId: sid, objectId: oid, generation: 1 } }]);
        } else {
          opened.session.cancel();
          opened.session.call("Mod1.StepRun", 0);
        }
      }
      assert.equal(opened.session.close(), true);
      assert.equal(live.size, 0, `leaked handles [${[...live]}] in fuzz session ${s}`);
    }
  }
});

test("onDemandBodies isolates broken dead procedures while running healthy macros and reporting broken_procedures", () => {
  const SID = 920n;
  const src = [
    "Option Explicit",
    "Public Sub RunHealthy()",
    '  Debug.Print "healthy-ok"',
    "End Sub",
    "Public Sub DeadOrphan()",
    "  MissingControl1.Text = 1",
    "End Sub",
    "Public Sub CallDead()",
    "  On Error Resume Next",
    "  DeadOrphan",
    '  Debug.Print "should-not-run"',
    "End Sub",
  ].join("\n");
  const host = {
    sessionId: SID,
    roots: [],
    getRoot: (name) => ({ err: { kind: "unknown_root", name } }),
    invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
  };

  // Default strict mode refuses the project cleanly.
  const strict = vb.openProjectHosted([{ name: "M.bas", kind: "standard", source: src }], host, { sessionId: SID });
  assert.equal(strict.status, STATUS.INVALID);

  // Opt-in onDemandBodies compiles healthy macros, lists DeadOrphan in broken_procedures,
  // and fails uncatchably with VB2103 only if DeadOrphan is actually called.
  const lazy = vb.openProjectHosted([{ name: "M.bas", kind: "standard", source: src }], host, {
    sessionId: SID,
    onDemandBodies: true,
  });
  assert.equal(lazy.status, STATUS.OK, lazy.diagnostics);
  const info = lazy.session.programInfo();
  assert.equal(info.status, STATUS.OK);
  assert.deepEqual(
    info.info.macros.map((m) => m.name),
    ["RunHealthy", "CallDead"],
  );
  assert.equal(info.info.broken_procedures?.length, 1);
  assert.equal(info.info.broken_procedures[0].name, "DeadOrphan");
  assert.equal(info.info.broken_procedures[0].code, "VB2103");

  const ok = lazy.session.call("RunHealthy");
  assert.equal(ok.status, STATUS.OK, ok.diagnostics);
  assert.equal(ok.output, "healthy-ok\n");

  const fail = lazy.session.call("CallDead");
  assert.equal(fail.status, STATUS.INVALID);
  assert.equal(fail.errorCode, "VB2103");
  assert.equal(fail.output, "");
  assert.equal(lazy.session.close(), true);
});

test("sourceBytes defaults to 1 MiB for plain projects and honors explicit overrides on Office containers", () => {
  const SID = 921n;
  const host = {
    sessionId: SID,
    roots: ["ActiveDocument", "ThisDocument"],
    getRoot: (name) => ({ err: { kind: "unknown_root", name } }),
    invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
  };

  // Explicit small sourceBytes limit overrides the 8 MiB Office container default.
  const tooSmall = vb.openOfficeHosted(WORD_EMPTY_DOC_DOCM, host, {
    typelibs: TYPELIB.WORD,
    sessionId: SID,
    limits: { sourceBytes: 16 },
  });
  assert.equal(tooSmall.status, STATUS.LIMIT);
  assert.match(tooSmall.diagnostics, /VB0002/);

  // Plain openProjectHosted keeps the 1 MiB default unless overridden.
  const bigComment = `' ${"x".repeat(1_100_000)}\nSub Main()\nDebug.Print "big-ok"\nEnd Sub\n`;
  const plainDefault = vb.openProjectHosted([{ name: "Big.bas", kind: "standard", source: bigComment }], host, {
    sessionId: SID,
  });
  assert.equal(plainDefault.status, STATUS.LIMIT);
  assert.match(plainDefault.diagnostics, /VB0002/);

  const plainExpanded = vb.openProjectHosted([{ name: "Big.bas", kind: "standard", source: bigComment }], host, {
    sessionId: SID,
    limits: { sourceBytes: 2_000_000 },
  });
  assert.equal(plainExpanded.status, STATUS.OK, plainExpanded.diagnostics);
  const res = plainExpanded.session.call("Main");
  assert.equal(res.status, STATUS.OK, res.diagnostics);
  assert.equal(res.output, "big-ok\n");
  assert.equal(plainExpanded.session.close(), true);
});

test("Stage 2 WASM TLV: hitting instruction limit right after Close reply never double-releases FsHandle", () => {
  const SID = 922n;
  const src = [
    "Sub Main()",
    '  Open "C:\\a.txt" For Output As #1',
    "  Close #1",
    '  Debug.Print "done"',
    "End Sub",
  ].join("\n");
  // Sweep small instruction budgets around Close #1 so VB5002 lands right after Close reply.
  for (let budget = 1; budget <= 20; budget++) {
    const openFs = new Set();
    let nextId = 1;
    const host = {
      sessionId: SID,
      roots: [],
      getRoot: (n) => ({ err: { kind: "unknown_root", name: n } }),
      invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
      filesystem: {
        close(h) {
          const k = `${h.id}:${h.generation}`;
          assert.equal(openFs.has(k), true, `budget=${budget}: double-released FsHandle ${k}`);
          openFs.delete(k);
        },
        handle(req) {
          if (req.op === "open") {
            const h = { id: nextId++, generation: 1 };
            openFs.add(`${h.id}:${h.generation}`);
            return { kind: "handle", handle: h };
          }
          if (req.op === "close") {
            const k = `${req.handle.id}:${req.handle.generation}`;
            assert.equal(openFs.has(k), true, `budget=${budget}: double-closed FsHandle ${k}`);
            openFs.delete(k);
            return { kind: "unit" };
          }
          return { kind: "unit" };
        },
      },
    };
    const opened = vb.openProjectHosted([{ name: "CloseBudget.bas", kind: "standard", source: src }], host, {
      sessionId: SID,
      capabilities: { filesystem: true },
      limits: { instructions: budget },
    });
    assert.equal(opened.status, STATUS.OK, opened.diagnostics);
    const r = opened.session.call("Main");
    assert.ok(r.status === STATUS.OK || r.status === STATUS.LIMIT, `budget=${budget}: unexpected status ${r.status}`);
    assert.equal(opened.session.close(), true);
    assert.equal(openFs.size, 0, `budget=${budget}: leaked FsHandles ${[...openFs]}`);
  }
});

test("audit 326ce53 regressions: HostValue.Single (VarType 4), Unicode Format$, 1E+307%, on-demand fast call, and FileCopy duplicate handle", () => {
  // 1. HostValue.Single (tag 0x10) preserves VarType 4 (Single) in both directions.
  const SID = 923n;
  let receivedSingle = null;
  const singleHost = {
    sessionId: SID,
    roots: ["Font"],
    getRoot: (name) => name === "Font" ? { sessionId: SID, objectId: 1, generation: 1 } : { err: { kind: "unknown_root", name } },
    invoke: (_r, member, kind, args) => {
      if (member === "Size" && kind === INVOKE_KIND.PROPERTY_GET) {
        return { ok: { kind: "single", value: 12.5 } };
      }
      if (member === "Size" && kind === INVOKE_KIND.PROPERTY_LET) {
        receivedSingle = args[0];
        return { ok: { kind: "empty" } };
      }
      return { err: { kind: "unknown_member", name: member } };
    },
  };
  const singleSrc = [
    "Sub Main()",
    "  Dim v As Variant",
    "  v = Font.Size",
    '  Debug.Print VarType(v) & "|" & TypeName(v) & "|" & CStr(v)',
    "  Dim s As Single: s = 14.25!",
    "  Font.Size = s",
    '  Debug.Print Format$(#2020-05-07#, "yyyy年mm月dd日") & "|" & Format$(1E+307, "0.0E+00%")',
    "End Sub",
  ].join("\n");
  const openedSingle = vb.openProjectHosted([{ name: "Single.bas", kind: "standard", source: singleSrc }], singleHost, {
    sessionId: SID,
  });
  assert.equal(openedSingle.status, STATUS.OK, openedSingle.diagnostics);
  const rSingle = openedSingle.session.call("Main");
  assert.equal(rSingle.status, STATUS.OK, rSingle.diagnostics);
  assert.equal(rSingle.output, "4|Single|12.5\n2020年05月07日|1.0E+309%\n");
  assert.deepEqual(receivedSingle, { kind: "single", value: 14.25 });
  assert.equal(openedSingle.session.close(), true);

  // 2. onDemandBodies: calling a broken Sub AFTER a healthy Sub must still report its compile error (not silently succeed).
  const onDemandSrc = [
    "Sub Good(): Debug.Print \"ok\": End Sub",
    "Sub Broken(): If 1 Then: End Sub",
    "Sub CallBoth(): Good: Broken: End Sub",
  ].join("\n");
  const openedOD = vb.openProjectHosted([{ name: "OD.bas", kind: "standard", source: onDemandSrc }], singleHost, {
    sessionId: SID,
    onDemandBodies: true,
  });
  assert.equal(openedOD.status, STATUS.OK, openedOD.diagnostics);
  const rOD = openedOD.session.call("CallBoth");
  assert.equal(rOD.status, STATUS.INVALID);
  assert.equal(rOD.errorCode, "VB2001");
  assert.equal(openedOD.session.close(), true);

  // 3. FileCopy duplicate handle returned by faulty FS host -> VB4003 and at most one close per handle.
  const openFs = new Set();
  const dupHost = {
    sessionId: SID,
    roots: [],
    getRoot: (n) => ({ err: { kind: "unknown_root", name: n } }),
    invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
    filesystem: {
      close(h) {
        const k = `${h.id}:${h.generation}`;
        assert.equal(openFs.has(k), true, `double close on duplicate handle ${k}`);
        openFs.delete(k);
      },
      handle(req) {
        if (req.op === "open") {
          const h = { id: 1, generation: 1 };
          openFs.add("1:1");
          return { kind: "handle", handle: h };
        }
        if (req.op === "close") {
          const k = `${req.handle.id}:${req.handle.generation}`;
          assert.equal(openFs.has(k), true, `double close on duplicate handle ${k}`);
          openFs.delete(k);
          return { kind: "unit" };
        }
        return { kind: "unit" };
      },
    },
  };
  const copySrc = 'Sub Main()\n  FileCopy "C:\\a.txt", "C:\\b.txt"\nEnd Sub\n';
  const openedCopy = vb.openProjectHosted([{ name: "DupCopy.bas", kind: "standard", source: copySrc }], dupHost, {
    sessionId: SID,
    capabilities: { filesystem: true },
  });
  assert.equal(openedCopy.status, STATUS.OK, openedCopy.diagnostics);
  const rCopy = openedCopy.session.call("Main");
  assert.equal(rCopy.status, STATUS.UNSUPPORTED);
  assert.equal(rCopy.errorCode, "VB4003");
  assert.equal(openedCopy.session.close(), true);
  assert.equal(openFs.size, 0);
});

test("audit ce32977 regressions: Tree13 lazy UDT templates, immediate host handle release in UDTs, FileDateTime serial bounds, and Put/Get Variant forms", async () => {
  const SID = 9932977n;

  // 1. Tree13 unallocated dynamic UDT arrays must not allocate multi-MB template trees.
  const tree13 =
    "Type T0\n  x As Long\nEnd Type\n" +
    Array.from({ length: 13 }, (_, i) => `Type T${i + 1}\n  a() As T${i}\n  b() As T${i}\nEnd Type\n`).join("") +
    "Sub Main()\n  Dim z As T13\n  Debug.Print 17\nEnd Sub\n";
  const vbTree = await VisualBlood.create(module);
  const beforeMem = vbTree.memoryBytes;
  const oTree = vbTree.openProjectHosted(
    [{ name: "Tree13.bas", kind: "standard", source: tree13 }],
    { sessionId: SID, roots: [], getRoot: (n) => ({ err: { kind: "unknown_root", name: n } }), invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }) },
    { sessionId: SID, limits: { stringBytes: 4096, instructions: 100 } },
  );
  assert.equal(oTree.status, STATUS.OK, oTree.diagnostics);
  const rTree = oTree.session.call("Main");
  const afterMem = vbTree.memoryBytes;
  assert.equal(oTree.session.close(), true);
  assert.equal(rTree.status, STATUS.OK, rTree.diagnostics);
  assert.equal(rTree.output, "17\n");
  assert.ok(afterMem - beforeMem < 256 * 1024, `Tree13 grew memory by ${afterMem - beforeMem} bytes`);

  // 2. Host handles stored in local UDTs / UDT arrays must release immediately on procedure exit.
  for (const body of [
    "Dim p As Item\n  Set p.ref = Factory.Make()",
    "Dim p As Parent\n  Set p.children(1).ref = Factory.Make()",
  ]) {
    const refSrc = `Type Item\n  ref As Object\nEnd Type\nType Parent\n  children(1 To 2) As Item\nEnd Type\nSub Fill()\n  ${body}\nEnd Sub\nSub Main()\n  Fill\nEnd Sub\n`;
    let nextId = 2;
    const released = [];
    const oRef = vb.openProjectHosted(
      [{ name: "Ref.bas", kind: "standard", source: refSrc }],
      {
        sessionId: SID,
        roots: ["Factory"],
        getRoot: () => ({ sessionId: SID, objectId: 1, generation: 1 }),
        invoke: (_h, m) => (m === "Make" ? { kind: "object", handle: { sessionId: SID, objectId: nextId++, generation: 1 } } : { kind: "empty" }),
        releaseHandle: (h) => released.push(h.objectId),
      },
      { sessionId: SID, roots: ["Factory"] },
    );
    assert.equal(oRef.status, STATUS.OK, oRef.diagnostics);
    assert.equal(oRef.session.call("Main").status, STATUS.OK);
    assert.deepEqual(released, [1, 2]);
    assert.equal(oRef.session.call("Main").status, STATUS.OK);
    assert.deepEqual(released, [1, 2, 1, 3]);
    assert.equal(oRef.session.close(), true);
  }

  // 3. Invalid host mtimeSerial in FileDateTime must be rejected with VB4003.
  const dtSrc = 'Sub Main()\n  Debug.Print FileDateTime("C:\\a.txt")\nEnd Sub\n';
  for (const badSerial of [3000000, Number.NaN, -700000, Number.POSITIVE_INFINITY]) {
    const oDt = vb.openProjectHosted(
      [{ name: "Dt.bas", kind: "standard", source: dtSrc }],
      {
        sessionId: SID,
        roots: [],
        getRoot: (n) => ({ err: { kind: "unknown_root", name: n } }),
        invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
        filesystem: {
          close: () => {},
          handle: () => ({ kind: "meta", size: 0n, isDir: false, readOnly: false, hidden: false, system: false, archive: false, mtimeSerial: badSerial }),
        },
      },
      { sessionId: SID, capabilities: { filesystem: true } },
    );
    assert.equal(oDt.status, STATUS.OK, oDt.diagnostics);
    const rDt = oDt.session.call("Main");
    assert.equal(oDt.session.close(), true);
    assert.equal(rDt.status, STATUS.UNSUPPORTED);
    assert.equal(rDt.errorCode, "VB4003");
  }
});

test("audit 549e23c regressions: For Each ByRef owner lock, UDT fixed-array Get, fixed-target storage cap, and failed With Error 91", async () => {
  const SID = 9954923n;

  // 1. Owner.bas: Erase p inside For Each over ByRef p(1).data raises Error 10 (no trap).
  const ownerSrc = [
    "Type Item",
    "  data() As Long",
    "End Type",
    "Dim p() As Item",
    "Sub Visit(ByRef a() As Long)",
    "  Dim e As Variant",
    "  On Error Resume Next",
    "  For Each e In a",
    '    Debug.Print "e=" & e',
    "    Erase p",
    '    Debug.Print "er=" & Err.Number',
    "  Next e",
    "End Sub",
    "Sub Main()",
    "  ReDim p(1 To 1)",
    "  ReDim p(1).data(1 To 2)",
    "  p(1).data(1) = 49",
    "  p(1).data(2) = 55",
    "  Visit p(1).data",
    "End Sub",
  ].join("\n");
  const rOwner = vb.run(ownerSrc);
  assert.equal(rOwner.status, STATUS.OK, rOwner.diagnostics);
  assert.equal(rOwner.output, "e=49\ner=10\ne=55\ner=10\n");

  // 2. With g.q(i) under On Error Resume Next never reuses stale ref or stops with VB5903.
  const withSrc = [
    "Type T",
    "  k As Long",
    "End Type",
    "Type U",
    "  q(1 To 2) As T",
    "End Type",
    "Dim g As U",
    "Function Total(u As U, n As Long) As Long",
    "  On Error Resume Next",
    "  With u.q(n)",
    "    Total = .k",
    "  End With",
    "  If Err.Number <> 0 Then Total = -1",
    "End Function",
    "Sub Main()",
    "  Dim i As Long",
    "  On Error Resume Next",
    "  For i = 1 To 3",
    "    With g.q(i)",
    "      .k = i * 10",
    "    End With",
    "  Next",
    '  Debug.Print g.q(1).k & "," & g.q(2).k',
    "  Dim u2 As U",
    "  Debug.Print Total(u2, 7)",
    "End Sub",
  ].join("\n");
  const rWith = vb.run(withSrc);
  assert.equal(rWith.status, STATUS.OK, rWith.diagnostics);
  assert.equal(rWith.output, "10,20\n-1\n");

  const makeFsHost = (seed = {}) => {
    const files = new Map(Object.entries(seed).map(([k, v]) => [k.toLowerCase(), new Uint8Array(v)]));
    const open = new Map();
    let nextH = 1;
    const host = {
      sessionId: SID,
      roots: [],
      getRoot: (n) => ({ err: { kind: "unknown_root", name: n } }),
      invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
      filesystem: {
        close: (h) => open.delete(h.id),
        handle(req) {
          switch (req.op) {
            case "open": {
              const key = req.path.toLowerCase();
              if (!files.has(key)) files.set(key, new Uint8Array(0));
              const id = nextH++;
              open.set(id, key);
              return { kind: "handle", handle: { sessionId: SID, id } };
            }
            case "close":
              open.delete(req.handle.id);
              return { kind: "unit" };
            case "metadata": {
              const data = files.get(req.path.toLowerCase());
              if (!data) return { kind: "err", error: "not_found" };
              return { kind: "meta", size: BigInt(data.length), isDir: false, readOnly: false, hidden: false, system: false, archive: false, mtimeSerial: 45293.0 };
            }
            case "read_at": {
              const key = open.get(req.handle.id);
              const data = files.get(key) ?? new Uint8Array(0);
              const off = Number(req.offset);
              const len = Number(req.len);
              return { kind: "bytes", data: data.slice(off, off + len) };
            }
            case "write_at": {
              const key = open.get(req.handle.id);
              const prev = files.get(key) ?? new Uint8Array(0);
              const off = Number(req.offset);
              const end = Math.max(prev.length, off + req.data.length);
              const next = new Uint8Array(end);
              next.set(prev);
              next.set(req.data, off);
              files.set(key, next);
              return { kind: "unit" };
            }
            default:
              return { kind: "err", error: "denied" };
          }
        },
      },
    };
    return { host, openCount: () => open.size };
  };

  // 3. Crash.bas: Get #1,1,p then Get #1,1,p.a succeeds with 0 traps and 0 leaked FsHandles.
  const crashSrc = [
    "Type Child",
    "  v As Long",
    "End Type",
    "Type Parent",
    "  a(1 To 2) As Child",
    "End Type",
    "Sub Main()",
    "  Dim p As Parent",
    '  Open "C:\\t.bin" For Binary As #1',
    "  p.a(2).v = 37",
    "  Put #1, 1, p",
    "  Get #1, 1, p",
    "  Get #1, 1, p.a",
    "  Debug.Print p.a(2).v",
    "  Close #1",
    "End Sub",
  ].join("\n");
  const memFs = makeFsHost();
  const oCrash = vb.openProjectHosted(
    [{ name: "Crash.bas", kind: "standard", source: crashSrc }],
    memFs.host,
    { sessionId: SID, capabilities: { filesystem: true } },
  );
  assert.equal(oCrash.status, STATUS.OK, oCrash.diagnostics);
  const rCrash = oCrash.session.call("Main");
  assert.equal(oCrash.session.close(), true);
  assert.equal(rCrash.status, STATUS.OK, rCrash.diagnostics);
  assert.equal(rCrash.output, "37\n");
  assert.equal(memFs.openCount(), 0);

  // 4. SilentLimit: 3000-byte tagged string into fixed local Variant array stops with VB5004 under 2048-byte limit.
  const limSrc = [
    "Sub Main()",
    "  Dim a(1 To 1) As Variant",
    '  Open "C:\\big.bin" For Binary As #1',
    "  Get #1, 1, a",
    "  Close #1",
    "End Sub",
  ].join("\n");
  const bigBytes = new Uint8Array(3004);
  bigBytes[0] = 8;
  bigBytes[1] = 0;
  bigBytes[2] = 184;
  bigBytes[3] = 11;
  bigBytes.fill(65, 4);
  const limFs = makeFsHost({ "C:\\big.bin": bigBytes });
  const oLim = vb.openProjectHosted(
    [{ name: "Lim.bas", kind: "standard", source: limSrc }],
    limFs.host,
    { sessionId: SID, capabilities: { filesystem: true }, limits: { stringBytes: 2048 } },
  );
  assert.equal(oLim.status, STATUS.OK, oLim.diagnostics);
  const rLim = oLim.session.call("Main");
  assert.equal(oLim.session.close(), true);
  assert.equal(rLim.status, STATUS.LIMIT);
  assert.equal(rLim.errorCode, "VB5004");
  assert.equal(limFs.openCount(), 0);
});

test("audit 88621c2: WASM fs lease tracking, non-finite Single/Double rejection, and host default-member probes", async () => {
  const vbInst = await VisualBlood.create(module);
  const SID = 88621n;

  // 1. Closed FS handles must not trigger duplicate cleanup on close or failure.
  const fsEvents = [];
  let nextId = 0;
  const rawFsHost = {
    sessionId: SID,
    roots: [],
    getRoot: (n) => ({ err: { kind: "unknown_root", name: n } }),
    invoke: (_r, m) => ({ err: { kind: "unknown_member", name: m } }),
    filesystem: {
      close(h) {
        fsEvents.push(`close${h.id}`);
      },
      handle(req) {
        if (req.op === "open") {
          const id = ++nextId;
          fsEvents.push(`open${id}`);
          return { kind: "handle", handle: { id, generation: 1 } };
        }
        if (req.op === "close") {
          fsEvents.push(`close${req.handle.id}`);
          return { kind: "unit" };
        }
        if (req.op === "write_at") return { kind: "unit" };
        return { kind: "err", error: "not_found" };
      },
    },
    releaseFsHandle(h) {
      fsEvents.push(`cleanup${h.id}`);
    },
  };
  const openCloseSrc = [
    "Sub One()",
    '  Open "C:\\a.txt" For Output As #1',
    "  Close #1",
    "End Sub",
  ].join("\n");
  const openedFs = vbInst.openProjectHosted(
    [{ name: "FsTrack.bas", kind: "standard", source: openCloseSrc }],
    rawFsHost,
    { sessionId: SID, capabilities: { filesystem: true } },
  );
  assert.equal(openedFs.status, STATUS.OK, openedFs.diagnostics);
  assert.equal(openedFs.session.call("One").status, STATUS.OK);
  assert.equal(openedFs.session.call("One").status, STATUS.OK);
  assert.deepEqual(fsEvents, ["open1", "close1", "open2", "close2"]);
  assert.equal(openedFs.session.close(), true);
  assert.deepEqual(fsEvents, ["open1", "close1", "open2", "close2"]);

  // 2. Out-of-range Single (1e39) and NaN/Infinity Single/Double are rejected cleanly.
  assert.throws(() => encodeHostReply({ ok: { kind: "single", value: 1e39 } }), RangeError);
  assert.throws(() => encodeHostReply({ ok: { kind: "single", value: Number.NaN } }), RangeError);
  assert.throws(() => encodeHostReply({ ok: { kind: "double", value: Number.POSITIVE_INFINITY } }), RangeError);
  assert.throws(() => encodeHostReply({ ok: { kind: "double", value: Number.NaN } }), RangeError);

  const singleSrc = [
    "Sub Main()",
    "  Dim v As Variant: v = Probe.Val",
    '  Debug.Print TypeName(v) & "=" & v',
    "End Sub",
  ].join("\n");
  const probeH = { sessionId: SID, objectId: 1, generation: 1 };
  const badSingleHost = {
    sessionId: SID,
    roots: ["Probe"],
    getRoot(name) {
      return name === "Probe" ? probeH : { err: { kind: "unknown_root", name } };
    },
    invoke(_recv, member) {
      if (member === "Val") return { ok: { kind: "single", value: 1e39 } };
      return { err: { kind: "unknown_member", name: member } };
    },
  };
  const oBad = vbInst.openProjectHosted(
    [{ name: "BadSingle.bas", kind: "standard", source: singleSrc }],
    badSingleHost,
    { sessionId: SID },
  );
  assert.equal(oBad.status, STATUS.OK, oBad.diagnostics);
  const rBad = oBad.session.call("Main");
  assert.equal(oBad.session.close(), true);
  assert.equal(rBad.status, STATUS.UNSUPPORTED);
  assert.equal(rBad.errorCode, "VB4003");

  // 3. IsNumeric/IsEmpty/VarType probe host default member and fall back for non-default host objects.
  const cellH = { sessionId: SID, objectId: 10, generation: 1 };
  const sheetH = { sessionId: SID, objectId: 11, generation: 1 };
  const probeHost = {
    sessionId: SID,
    roots: ["Cell", "Sheet"],
    getRoot(name) {
      if (name === "Cell") return cellH;
      if (name === "Sheet") return sheetH;
      return { err: { kind: "unknown_root", name } };
    },
    invoke(recv, member) {
      if (recv.objectId === 10 && member === "") return { ok: { kind: "double", value: 4.5 } };
      return { err: { kind: "unknown_member", name: member } };
    },
  };
  const probeSrc = [
    "Sub Main()",
    '  Debug.Print IsNumeric(Cell) & "," & IsEmpty(Cell) & "," & VarType(Cell) & "|" & IsNumeric(Sheet) & "," & VarType(Sheet)',
    "End Sub",
  ].join("\n");
  const oProbe = vbInst.openProjectHosted(
    [{ name: "ProbeHost.bas", kind: "standard", source: probeSrc }],
    probeHost,
    { sessionId: SID },
  );
  assert.equal(oProbe.status, STATUS.OK, oProbe.diagnostics);
  const rProbe = oProbe.session.call("Main");
  assert.equal(oProbe.session.close(), true);
  assert.equal(rProbe.status, STATUS.OK, rProbe.diagnostics);
  assert.equal(rProbe.output, "True,False,5|False,9\n");
});
