"use strict";

// Runs production bridge.js and app.js in a Node VM, without external packages.
// Covers message correlation/lifecycle and the same table model used by the UI.
// It does not claim to test VBA, native COM or Excel behavior.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const source = fs.readFileSync(path.join(__dirname, "../../web/plugins/workbench/app.js"), "utf8");
const context = vm.createContext({ window: { setTimeout, clearTimeout }, console });
vm.runInContext(fs.readFileSync(path.join(__dirname, "../../web/core/bridge.js"), "utf8"), context, { filename: "bridge.js" });
assert.equal(typeof context.window.RNBridge.createClient, "function");
assert.equal(context.window.RNAApp, undefined, "The transport module must not initialize the demo UI.");
vm.runInContext(source, context, { filename: "app.js" });
vm.runInContext(fs.readFileSync(path.join(__dirname, "../../web/ui/shell.js"), "utf8"), context, { filename: "shell.js" });
const app = context.window.RNAApp;
const shell = context.window.RNShell;
const plain = (value) => JSON.parse(JSON.stringify(value));

function clock() {
  let now = 0;
  let sequence = 0;
  const tasks = new Map();
  return {
    setTimer(fn, delay) { const id = ++sequence; tasks.set(id, { fn, at: now + delay }); return id; },
    clearTimer(id) { tasks.delete(id); },
    tick(duration) {
      const end = now + duration;
      for (;;) {
        const next = [...tasks.entries()].filter(([, task]) => task.at <= end).sort((a, b) => a[1].at - b[1].at)[0];
        if (!next) break;
        now = next[1].at;
        tasks.delete(next[0]);
        next[1].fn();
      }
      now = end;
    },
    count() { return tasks.size; }
  };
}

function harness(overrides = {}) {
  const timers = clock();
  const listeners = new Set();
  const sent = [];
  const transport = {
    addEventListener(name, listener) { assert.equal(name, "message"); listeners.add(listener); },
    removeEventListener(name, listener) { assert.equal(name, "message"); listeners.delete(listener); },
    postMessage(value) { sent.push(plain(value)); }
  };
  const client = app.createRpcClient(transport, { prefix: "test", timeoutMs: 100,
    setTimer: timers.setTimer, clearTimer: timers.clearTimer, ...overrides });
  return { client, timers, sent, listeners, transport,
    emit(data) { for (const listener of [...listeners]) listener({ data }); } };
}

let passed = 0;
async function test(name, run) { await run(); passed += 1; process.stdout.write("PASS " + name + "\n"); }

(async function () {
  await test("RPC correlates concurrent out-of-order replies; unknown/duplicate IDs are ignored", async () => {
    const h = harness();
    const first = h.client.request("app.info", {});
    const second = h.client.request("excel.sheets", {});
    assert.deepEqual(h.sent.map(x => x.id), ["test-1", "test-2"]);
    h.emit({ id: "unknown", ok: true, result: "wrong" });
    assert.equal(h.client.pendingCount(), 2);
    h.emit({ id: "test-2", ok: true, result: { sheets: [] } });
    assert.deepEqual(plain(await second), { sheets: [] });
    assert.equal(h.client.pendingCount(), 1);
    h.emit({ id: "test-2", ok: true, result: "duplicate" });
    h.emit({ id: "test-1", ok: true, result: { workbook: "Book.xlsx" } });
    assert.deepEqual(plain(await first), { workbook: "Book.xlsx" });
    assert.equal(h.timers.count(), 0);
    h.client.dispose();
    assert.equal(h.listeners.size, 0);
  });

  await test("RPC error envelopes reject with code and malformed replies do not resolve", async () => {
    const h = harness();
    const denied = h.client.request("excel.writeRange", {});
    h.emit({ id: "test-1", ok: false, error: { code: "WRITE_DISABLED", message: "Disabled" } });
    await assert.rejects(denied, error => error.code === "WRITE_DISABLED" && error.message === "Disabled");
    const malformed = h.client.request("app.info", {});
    h.emit({ id: "test-2", ok: true });
    await assert.rejects(malformed, error => error.code === "PROTOCOL_ERROR");
    assert.equal(h.client.pendingCount(), 0);
    assert.equal(h.timers.count(), 0);
    h.client.dispose();
  });

  await test("RPC timeout removes only that request and never retries a write", async () => {
    const h = harness();
    const write = h.client.request("excel.writeRange", { sheet: "Data", address: "A1", values: [["=1+1"]] });
    h.timers.tick(99);
    assert.equal(h.client.pendingCount(), 1);
    h.timers.tick(1);
    await assert.rejects(write, error => error.code === "TIMEOUT");
    assert.equal(h.client.pendingCount(), 0);
    assert.equal(h.sent.length, 1);
    h.emit({ id: "test-1", ok: true, result: { writtenRows: 1 } });
    const next = h.client.request("app.info", {});
    h.emit({ id: "test-2", ok: true, result: "fresh" });
    assert.equal(await next, "fresh");
    assert.equal(h.timers.count(), 0);
    h.client.dispose();
  });

  await test("RPC disposal, absent host and postMessage failures clean pending work", async () => {
    const h = harness();
    const pending = h.client.request("app.info", {});
    h.client.dispose();
    await assert.rejects(pending, error => error.code === "CLIENT_CLOSED");
    await assert.rejects(h.client.request("app.info", {}), error => error.code === "CLIENT_CLOSED");
    assert.equal(h.timers.count(), 0);
    assert.equal(h.listeners.size, 0);
    const noHost = app.createRpcClient(null);
    await assert.rejects(noHost.request("app.info", {}), error => error.code === "NO_HOST");
    const broken = harness();
    broken.transport.postMessage = () => { throw new Error("Native window closed"); };
    await assert.rejects(broken.client.request("app.info", {}), error => error.code === "TRANSPORT_ERROR");
    assert.equal(broken.client.pendingCount(), 0);
    assert.equal(broken.timers.count(), 0);
    broken.client.dispose();
  });

  await test("RPC checks serialized size and cyclic parameters before sending", async () => {
    const h = harness({ maxMessageChars: 256 });
    await assert.rejects(h.client.request("excel.writeRange", { value: "x".repeat(300) }), error => error.code === "LIMIT_EXCEEDED");
    const cycle = {}; cycle.self = cycle;
    await assert.rejects(h.client.request("app.info", cycle), error => error.code === "INVALID_REQUEST");
    await assert.rejects(h.client.request("", {}), error => error.code === "INVALID_REQUEST");
    assert.equal(h.sent.length, 0);
    assert.equal(h.timers.count(), 0);
    h.client.dispose();
  });

  await test("Unsolicited host events do not consume a pending reply", async () => {
    const events = [];
    const h = harness({ onEvent: event => events.push(event.event) });
    const request = h.client.request("app.info", {});
    h.emit({ event: "host.ready" });
    assert.deepEqual(events, ["host.ready"]);
    assert.equal(h.client.pendingCount(), 1);
    h.emit({ id: "test-1", ok: true, result: {} });
    await request;
    h.client.dispose();
  });

  await test("Handshake captures session/page tokens and sends them with versioned requests", async () => {
    const h = harness();
    const handshake = h.client.request("app.info", {});
    assert.equal(h.sent[0].v, 1);
    assert.equal(h.sent[0].sessionId, undefined);
    h.emit({ v: 1, id: "test-1", ok: true, result: { sessionId: "session-a", pageId: "page-a" } });
    await handshake;
    const read = h.client.request("excel.readRange", { sheet: "Data", address: "A1" });
    assert.equal(h.sent[1].sessionId, "session-a");
    assert.equal(h.sent[1].pageId, "page-a");
    h.emit({ id: "test-2", ok: true, result: {} });
    await read;
    h.client.dispose();
  });

  await test("Backpressure bounds pending calls without posting rejected requests", async () => {
    const h = harness({ maxPending: 1 });
    const pending = h.client.request("app.info", {});
    await assert.rejects(h.client.request("excel.readRange", {}), e => e.code === "BUSY");
    assert.equal(h.sent.length, 1);
    assert.equal(h.timers.count(), 1);
    h.emit({ id: "test-1", ok: true, result: {} });
    await pending;
    h.client.dispose();
  });

  await test("Wrong protocol, mixed event/reply and oversized replies reject explicitly", async () => {
    const h = harness({ maxMessageChars: 300 });
    let req = h.client.request("app.info", {});
    h.emit({ v: 2, id: "test-1", ok: true, result: {} });
    await assert.rejects(req, e => e.code === "PROTOCOL_ERROR");
    req = h.client.request("app.info", {});
    h.emit({ event: "host.ready", id: "test-2", ok: true, result: {} });
    await assert.rejects(req, e => e.code === "PROTOCOL_ERROR");
    req = h.client.request("app.info", {});
    h.emit({ id: "test-3", ok: true, result: "x".repeat(300) });
    await assert.rejects(req, e => e.code === "LIMIT_EXCEEDED");
    h.client.dispose();
  });

  await test("Inspector hooks receive bounded metadata only and observer failures are isolated", async () => {
    const seen = [];
    const h = harness({ onRequest: meta => { seen.push(plain(meta)); throw new Error("broken observer"); },
      onResponse: meta => { seen.push(plain(meta)); throw new Error("broken observer"); } });
    const req = h.client.request("excel.writeRange", { values: [["private cell content"]] });
    h.emit({ id: "test-1", ok: true, result: { secret: "private cell content" } });
    assert.equal((await req).secret, "private cell content");
    assert.equal(seen.length, 2);
    assert.equal(JSON.stringify(seen).includes("private cell content"), false);
    assert.equal(seen[1].code, "OK");
    h.client.dispose();
  });

  await test("Per-page request budget is enforced and cannot reset ID sequence", async () => {
    const h = harness({ maxRequestsPerPage: 1 });
    const one = h.client.request("app.info", {});
    h.emit({ id: "test-1", ok: true, result: {} }); await one;
    await assert.rejects(h.client.request("app.info", {}), e => e.code === "SESSION_LIMIT");
    assert.equal(h.sent.length, 1);
    assert.throws(() => h.client.setMaxPending(undefined));
    assert.throws(() => h.client.setMaxMessageChars(0));
    assert.throws(() => h.client.setMaxRequestsPerPage(-1));
    h.client.dispose();
  });

  await test("History is bounded, returns copies and ignores completions of evicted rows", () => {
    const log = shell.createHistory(2);
    log.start({id:"1",method:"a",started:1}); log.start({id:"2",method:"b",started:2});
    log.start({id:"3",method:"c",started:3});
    log.finish({id:"1",status:"error",code:"LATE",durationMs:3});
    log.finish({id:"3",status:"ok",code:"OK",durationMs:1});
    assert.deepEqual(plain(log.list()).map(x=>x.id),["3","2"]);
    assert.equal(log.list()[0].code,"OK");
    const copy=log.list();copy[0].method="changed";
    assert.equal(log.list()[0].method,"c");
    log.clear();assert.equal(log.list().length,0);
    assert.deepEqual(plain(shell.readLayout({getItem:()=>{throw new Error("blocked");}})), {theme:"light",navCollapsed:false,inspectorCollapsed:false});
    assert.equal(shell.readLayout({getItem:()=>'{"theme":"unknown"}'}).theme,"light");
  });

  await test("A1 parser normalizes finite rectangles and rejects external/unbounded/oversized ranges", () => {
    assert.deepEqual(plain(app.parseAddress("$b$2:$D$4")), { address: "B2:D4", row: 2, column: 2, rows: 3, columns: 3, cells: 9 });
    assert.equal(app.parseAddress("A1:A1").address, "A1");
    assert.equal(app.parseAddress("XFD1048576").cells, 1);
    for (const bad of ["A0", "A01", "A1:", "A:A", "1:2", "A1,B2", "Sheet!A1", "[Book]A1", "NamedRange", "B2:A1", "XFE1", "A1048577", "A1:A10001"]) {
      assert.throws(() => app.parseAddress(bad), undefined, bad);
    }
    assert.equal(app.columnName(16384), "XFD");
  });

  await test("Table roundtrip preserves scalar types, empty strings, identifiers and Unicode/line breaks", () => {
    const input = [[null, "", 42, false, "00123", "12345678901234567890", "=1+1", "+SUM(A1)", "@x", "'prefix",
      "42", "true", "null", " \t", "中\nПривет\r\n", "\\n", '"quoted"', "</textarea><script>bad</script>"]];
    const model = app.createTableModel(input);
    assert.equal(model.isDirty(), false);
    assert.deepEqual(plain(model.values()), input);
    assert.equal(model.text(0, 14), JSON.stringify(input[0][14]));
    assert.deepEqual(plain(app.createTableModel([[null]]).values()), [[null]]);
    assert.deepEqual(plain(app.createTableModel([[""]]).values()), [[""]]);
    input[0][2] = 99;
    assert.equal(model.values()[0][2], 42);
  });

  await test("Table edits preserve formula-looking text and reject unsafe numeric writes", () => {
    const model = app.createTableModel([[1, null, "12345678901234567890"]]);
    model.setText(0, 0, "=1+1");
    model.setText(0, 1, "true");
    assert.equal(model.isDirty(), true);
    assert.deepEqual(plain(model.values()), [["=1+1", true, "12345678901234567890"]]);
    model.setText(0, 2, "12345678901234567890");
    assert.throws(() => model.values(), /\[1, 3\]/);
    model.setText(0, 2, '"12345678901234567890"');
    assert.equal(model.values()[0][2], "12345678901234567890");
    assert.throws(() => model.setText(2, 0, "x"));
  });

  await test("Matrix validation enforces shape, scalar values, safe integers and Excel text limits", () => {
    for (const bad of [[], [[]], [[1], [1, 2]], [[{}]], [[[1]]], [[NaN]], [[Infinity]], [[undefined]]]) {
      assert.throws(() => app.validateMatrix(bad, 100, true));
    }
    assert.throws(() => app.validateMatrix([[1, 2]], 1, true));
    assert.throws(() => app.validateMatrix([[9007199254740992]], 1, true));
    assert.throws(() => app.validateMatrix([["a\0b"]], 1, true));
    assert.throws(() => app.validateMatrix([["x".repeat(32768)]], 1, true));
    assert.equal(app.validateMatrix([["x".repeat(32767)]], 1, true)[0][0].length, 32767);
    assert.equal(app.validateMatrix([[9007199254740992]], 1, false)[0][0], 9007199254740992);
    assert.throws(() => app.parseCellInput("1e400"));
    assert.equal(app.parseCellInput("-42.5e2"), -4250);
    assert.equal(app.parseCellInput("00123"), "00123");
  });

  await test("Read result must match requested address and matrix dimensions", () => {
    const target = { sheet: "Данные", ...app.parseAddress("B2:C3") };
    const result = { sheet: "Данные", address: "$B$2:$C$3", rows: 2, columns: 2, values: [[1, 2], [3, 4]] };
    assert.equal(app.validateReadResult(result, target, 100), result);
    assert.throws(() => app.validateReadResult({ ...result, sheet: "Other" }, target, 100));
    assert.throws(() => app.validateReadResult({ ...result, address: "C2:D3" }, target, 100));
    assert.throws(() => app.validateReadResult({ ...result, values: [[1, 2]] }, target, 100));
  });

  process.stdout.write("\n" + passed + " frontend behavior tests passed. Native/VBA/Excel execution is not covered.\n");
})().catch(error => { console.error(error); process.exitCode = 1; });
