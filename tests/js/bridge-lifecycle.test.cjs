"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
require("../../web/core/bridge.js");
const contract = require("../../config/bridge.json");

function harness() {
  const port = new EventTarget();
  const sent = [];
  port.postMessage = message => sent.push(message);
  const client = RNBridge.createClient(port);
  const reply = (i, result) => port.dispatchEvent(new MessageEvent("message", {
    data: { id: sent[i].id, v: contract.version, ok: true, result }
  }));
  const hello = pageId => ({ sessionId: "binding", pageId, protocolVersion: contract.version, commands: contract.operations });
  return { sent, client, reply, hello };
}

test("aborting a request releases its waiter and ignores late delivery", async () => {
  const { client, sent, reply } = harness();
  const controller = new AbortController();
  const task = client.request("excel.writeRange", {}, { signal: controller.signal });
  controller.abort();
  await assert.rejects(task, { code: "ABORTED" });
  reply(0, { verified: true });
  await assert.rejects(client.request("excel.writeRange", {}, { signal: controller.signal }), { code: "ABORTED" });
  assert.equal(client.pendingCount(), 0);
  assert.equal(sent.length, 1);
  client.dispose();
});

test("a delayed handshake cannot replace a newer page or resolve a previous-page read", async () => {
  const { client, sent, reply, hello } = harness();
  const old = client.request("app.info", {});
  const fresh = client.request("app.info", {});
  reply(1, hello("page-2")); await fresh;
  reply(0, hello("page-1")); await assert.rejects(old, { code: "STALE_SESSION" });
  const read = client.request("excel.readRange", {});
  assert.equal(sent[2].pageId, "page-2");
  const rotated = client.request("app.info", {});
  reply(3, hello("page-3")); await rotated;
  await assert.rejects(read, { code: "STALE_SESSION" });
  reply(2, { values: [["stale"]] });
  assert.equal(client.pendingCount(), 0);
  client.dispose();
});

test("donor catalog validation rejects duplicate descriptors and unsupported commands", async () => {
  const { client, sent, reply, hello } = harness();
  const item = hello("page");
  const invalid = client.request("app.info", {});
  reply(0, { ...item, commands: [...item.commands, item.commands[0]] });
  await assert.rejects(invalid, { code: "PROTOCOL_ERROR" });
  const valid = client.request("app.info", {});
  reply(1, item); await valid;
  await assert.rejects(client.request("fs.read", {}), { code: "METHOD_NOT_FOUND" });
  assert.equal(sent.length, 2);
  client.dispose();
});
