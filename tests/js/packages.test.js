"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const { createRegistry } = require("../../web/core/package-registry.js");
const { registerLlm } = require("../../examples/text-assistant.cjs");
const catalog = require("../../config/packages.json");
const ref = (id, version = "1.0.0") => ({ id, version });
const descriptor = (id, kind = "library", dependencies = {}, version = "1.0.0") => ({ id, kind, dependencies, version });
const code = expected => error => error.code === expected;
function deferred() {
  let resolve, reject;
  const promise = new Promise((yes, no) => { resolve = yes; reject = no; });
  return { promise, resolve, reject };
}

test("the entire graph is checked before any factory can cause effects", async () => {
  const registry = createRegistry(); let created = 0;
  registry.register(descriptor("a.library"), () => { created++; return { exports: {} }; });
  registry.register(descriptor("root", "plugin", { "a.library": "1.0.0", "z.missing": "1.0.0" }), () => { created++; return { exports: {} }; });
  const scope = registry.createScope();
  await assert.rejects(scope.resolve(ref("root")), code("PACKAGE_NOT_FOUND"));
  assert.equal(created, 0);
  await scope.dispose();
});

test("an available version never substitutes for the required exact version", async () => {
  const registry = createRegistry(); let created = 0;
  registry.register(descriptor("library", "library", {}, "2.0.0"), () => { created++; return { exports: {} }; });
  registry.register(descriptor("plugin", "plugin", { library: "1.0.0" }), () => ({ exports: {} }));
  const scope = registry.createScope();
  await assert.rejects(scope.resolve(ref("plugin")), error => error.code === "VERSION_NOT_FOUND" && error.details.available[0] === "2.0.0");
  assert.equal(created, 0);
  await scope.dispose();
});

test("cycles and invalid dependency kinds fail before initialization", () => {
  const cycle = createRegistry();
  cycle.register(descriptor("first", "service", { second: "1.0.0" }), () => ({ exports: {} }));
  cycle.register(descriptor("second", "service", { first: "1.0.0" }), () => ({ exports: {} }));
  assert.throws(() => cycle.plan(ref("first")), code("DEPENDENCY_CYCLE"));
  const kinds = createRegistry();
  kinds.register(descriptor("service", "service"), () => ({ exports: {} }));
  kinds.register(descriptor("library", "library", { service: "1.0.0" }), () => ({ exports: {} }));
  assert.throws(() => kinds.plan(ref("library")), code("DEPENDENCY_KIND"));
  kinds.register(descriptor("plugin", "plugin"), () => ({ exports: {} }));
  kinds.register(descriptor("another", "service", { plugin: "1.0.0" }), () => ({ exports: {} }));
  assert.throws(() => kinds.plan(ref("another")), code("DEPENDENCY_KIND"));
});

test("concurrent resolutions share initialization within one scope but not between scopes", async () => {
  const registry = createRegistry(); let serial = 0;
  registry.register(descriptor("counter", "service"), async environment => {
    const value = ++serial;
    await Promise.resolve();
    return { exports: { value, owner: environment.context.owner } };
  });
  const first = registry.createScope({ context: { owner: "first" } });
  const second = registry.createScope({ context: { owner: "second" } });
  const [a, b, c] = await Promise.all([first.resolve(ref("counter")), first.resolve(ref("counter")), second.resolve(ref("counter"))]);
  assert.equal(a, b); assert.notEqual(a, c); assert.equal(serial, 2);
  assert.equal(a.owner, "first"); assert.equal(c.owner, "second");
  await first.dispose(); await second.dispose();
});

test("different dependency versions coexist without a global last-version-wins value", async () => {
  const registry = createRegistry();
  registry.register(descriptor("format", "library", {}, "1.0.0"), () => ({ exports: { version: 1 } }));
  registry.register(descriptor("format", "library", {}, "2.0.0"), () => ({ exports: { version: 2 } }));
  registry.register(descriptor("old", "service", { format: "1.0.0" }), e => ({ exports: e.imports.format }));
  registry.register(descriptor("new", "service", { format: "2.0.0" }), e => ({ exports: e.imports.format }));
  registry.register(descriptor("app", "plugin", { old: "1.0.0", new: "1.0.0" }), e => ({ exports: e.imports }));
  const scope = registry.createScope(), app = await scope.resolve(ref("app"));
  assert.equal(app.old.version, 1); assert.equal(app.new.version, 2);
  await scope.dispose();
});

test("registration snapshots the manifest and never replaces a running package revision", () => {
  const registry = createRegistry(), input = descriptor("shared");
  registry.register(input, () => ({ exports: {} }));
  input.dependencies.missing = "1.0.0"; input.version = "9.0.0";
  assert.equal(registry.plan(ref("shared")).length, 1);
  assert.throws(() => registry.register(descriptor("shared"), () => ({ exports: {} })), code("DUPLICATE_PACKAGE"));
  assert.throws(() => registry.register(descriptor("ranged", "library", {}, "^1.0.0"), () => ({ exports: {} })), code("INVALID_PACKAGE"));
  assert.throws(() => registry.register(descriptor("prerelease", "library", {}, "1.0.0-01"), () => ({ exports: {} })), code("INVALID_PACKAGE"));
});

test("libraries receive no injected host context, and dependencies stay scoped", async () => {
  const registry = createRegistry();
  registry.register(descriptor("math"), environment => {
    assert.equal(Object.hasOwn(environment, "context"), false);
    assert.equal(Object.isFrozen(environment.imports), true);
    return { exports: { add: (a, b) => a + b } };
  });
  registry.register(descriptor("service", "service", { math: "1.0.0" }), environment => {
    assert.equal(Object.isFrozen(environment.context), true);
    return { exports: { result: environment.imports.math.add(environment.context.value, 2) } };
  });
  const scope = registry.createScope({ context: { value: 3 } });
  assert.equal((await scope.resolve(ref("service"))).result, 5);
  await scope.dispose();
});

test("cleanup runs dependent before dependency, once, and continues after failure", async () => {
  const registry = createRegistry(), closed = [];
  registry.register(descriptor("storage", "service"), () => ({ exports: {}, dispose: () => closed.push("storage") }));
  registry.register(descriptor("app", "plugin", { storage: "1.0.0" }), () => ({ exports: {}, dispose: () => { closed.push("app"); throw new Error("cleanup fixture"); } }));
  const scope = registry.createScope(); await scope.resolve(ref("app"));
  const disposing = scope.dispose();
  assert.equal(scope.dispose(), disposing);
  await assert.rejects(disposing, error => error.code === "DISPOSE_FAILED" && error.details.failures[0].package === "app@1.0.0");
  assert.deepEqual(closed, ["app", "storage"]); assert.equal(scope.state, "cleanup-failed");
  await assert.rejects(scope.resolve(ref("app")), code("SCOPE_CLOSED"));
});

test("closing during an async factory cleans the late result instead of exposing it", async () => {
  const registry = createRegistry(), started = deferred(), finish = deferred(); let cleaned = 0;
  registry.register(descriptor("slow", "service"), async environment => {
    started.resolve(environment.signal);
    await finish.promise;
    return { exports: {}, dispose: () => { cleaned++; } };
  });
  const scope = registry.createScope(), resolving = scope.resolve(ref("slow"));
  const signal = await started.promise;
  const rejected = assert.rejects(resolving, code("SCOPE_CLOSED"));
  const disposing = scope.dispose();
  assert.equal(scope.state, "closing"); assert.equal(signal.aborted, true);
  finish.resolve(); await rejected; await disposing;
  assert.equal(cleaned, 1); assert.equal(scope.state, "closed");
});

test("reentrant disposal from an abort listener shares the original cleanup", async () => {
  const registry = createRegistry(); let scope, reentered, cleaned = 0;
  registry.register(descriptor("listener", "service"), environment => {
    environment.signal.addEventListener("abort", () => { reentered = scope.dispose(); });
    return { exports: {}, dispose: () => { cleaned++; } };
  });
  scope = registry.createScope(); await scope.resolve(ref("listener"));
  const disposing = scope.dispose();
  assert.equal(reentered, disposing); await disposing;
  assert.equal(cleaned, 1);
});

test("failed initialization is not retried implicitly in the same scope", async () => {
  const registry = createRegistry(); let attempts = 0;
  registry.register(descriptor("faulty", "service"), () => { attempts++; throw new Error("factory fixture"); });
  const scope = registry.createScope();
  await assert.rejects(scope.resolve(ref("faulty")), /factory fixture/);
  await assert.rejects(scope.resolve(ref("faulty")), /factory fixture/);
  assert.equal(attempts, 1); await scope.dispose();
  const fresh = registry.createScope(); await assert.rejects(fresh.resolve(ref("faulty")), /factory fixture/);
  assert.equal(attempts, 2); await fresh.dispose();
});

test("the LLM example reports a missing transport without fake output", async () => {
  const registry = createRegistry(); registerLlm(registry, catalog);
  const scope = registry.createScope(), llm = await scope.resolve(ref("platform.llm"));
  assert.equal(llm.available, false);
  await assert.rejects(llm.generate({}), code("LLM_TRANSPORT_UNAVAILABLE"));
  await scope.dispose();
});

test("the LLM service validates immutable request data and keeps credentials out of its contract", async () => {
  const registry = createRegistry(); registerLlm(registry, catalog); let calls = 0;
  const scope = registry.createScope({ context: { llmTransport: { generate: async request => {
    calls++; assert.equal(Object.isFrozen(request.messages[0]), true);
    return { text: request.messages[0].content, finishReason: "stop", usage: { outputTokens: 1 } };
  } } } });
  const llm = await scope.resolve(ref("platform.llm"));
  const input = { provider: "test-provider", model: "test-model", messages: [{ role: "user", content: "fixture" }] };
  const output = await llm.generate(input);
  assert.equal(output.text, "fixture"); assert.equal(Object.isFrozen(output.usage), true);
  await assert.rejects(llm.generate({ ...input, apiKey: "not-a-real-key" }), code("LLM_CONTRACT_INVALID"));
  assert.equal(calls, 1); await scope.dispose();
});

test("scope closure cancels active LLM work and waits for transport completion", async () => {
  const registry = createRegistry(); registerLlm(registry, catalog); const started = deferred(), finish = deferred();
  const scope = registry.createScope({ context: { llmTransport: { generate: async (request, options) => {
    started.resolve(options.signal); await finish.promise;
    return { text: "late provider result", finishReason: "stop" };
  } } } });
  const llm = await scope.resolve(ref("platform.llm"));
  const generating = llm.generate({ provider: "test", model: "test", messages: [{ role: "user", content: "test" }] });
  const signal = await started.promise, rejected = assert.rejects(generating, code("ABORTED"));
  const disposing = scope.dispose();
  assert.equal(signal.aborted, true); assert.equal(scope.state, "closing");
  finish.resolve(); await rejected; await disposing;
  assert.equal(scope.state, "closed");
  await assert.rejects(llm.generate({}), code("SERVICE_CLOSED"));
});
