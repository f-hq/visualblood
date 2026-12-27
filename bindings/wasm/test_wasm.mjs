// Tests the built module in Node. Usage: node bindings/wasm/test_wasm.mjs target/visualblood.wasm
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { inflateRawSync } from "node:zlib";
import {
  decodeStepMessage,
  encodeEventArgs,
  encodeHostReply,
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
