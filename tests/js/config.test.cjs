const test = require("node:test");
const assert = require("node:assert/strict");
const { load, validate, validateHost, validateBundle } = require("../../tools/validate.cjs");
test("shipped host and manifest resolve the packaged entry and all browser assets", () => {
  const host = load("config/host.json");
  validateHost(host);
  const app = load("web/app.json");
  assert.equal(require("node:path").win32.normalize("config\\" + host.paths.bundledApp), "web");
  validateBundle(app);
});
test("config, schema and capability errors fail closed", () => {
  for (const mutate of [v => v.schemaVersion++, v => delete v.webview2, v => v.extra = true,
    v => v.window.width = 319, v => v.permissions.allowWrite = "false", v => v.paths.documentApp = "../escape"]) {
    const value = load("config/host.json"); mutate(value); assert.throws(() => validateHost(value));
  }
  for (const mutate of [v => v.permissions.push("fs.write"), v => v.hostApi++, v => v.assets.splice(v.assets.indexOf("core/resources.js"), 1)]) {
    const value = load("web/app.json"); mutate(value); assert.throws(() => validateBundle(value));
  }
});
test("a future storage format or a fractional revision cannot be opened as format 1", () => {
  const schema = load("config/schemas/shared-text-v1.json");
  const record = { formatVersion: 1, revision: 1, text: "hello" };
  validate(schema, record);
  assert.throws(() => validate(schema, { ...record, formatVersion: 2 }));
  assert.throws(() => validate(schema, { ...record, revision: 1.5 }));
});
