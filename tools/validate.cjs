"use strict";
// The repository schemas use this small set of JSON Schema keywords.
const fs = require("node:fs");
const path = require("node:path");
const root = path.resolve(__dirname, "..");
const load = name => JSON.parse(fs.readFileSync(path.join(root, name), "utf8"));
function validate(schema, value, location = "$", document = schema) {
  if (schema.$ref) {
    if (!schema.$ref.startsWith("#/")) throw Error("Unsupported schema reference");
    const target = schema.$ref.slice(2).split("/").reduce((o,k) => o[k], document);
    return validate(target,value,location,document);
  }
  if (Array.isArray(schema.type)) {
    for (const type of schema.type) {
      try { validate({...schema,type},value,location,document); return; } catch {}
    }
    throw Error("Invalid configuration at " + location);
  }
  const fail = () => { throw Error("Invalid configuration at " + location); };
  if (Object.hasOwn(schema, "const") && value !== schema.const) fail();
  if (schema.enum && !schema.enum.includes(value)) fail();
  switch (schema.type) {
    case "object":
      if (!value || typeof value !== "object" || Array.isArray(value)) fail();
      if (Object.keys(value).length > (schema.maxProperties ?? Infinity)) fail();
      for (const key of schema.required || []) if (!Object.hasOwn(value, key)) fail();
      for (const [key, child] of Object.entries(value)) {
        if (Object.hasOwn(schema.properties || {}, key)) validate(schema.properties[key], child, location + "." + key,document);
        else if (typeof schema.additionalProperties === "object") validate(schema.additionalProperties,child,location+"."+key,document);
        else if (schema.additionalProperties === false) fail();
      }
      break;
    case "array":
      if (!Array.isArray(value) || value.length < (schema.minItems ?? 0) || value.length > (schema.maxItems ?? Infinity)) fail();
      if (schema.uniqueItems && new Set(value).size !== value.length) fail();
      if (schema.items) value.forEach((item, i) => validate(schema.items, item, location + "[" + i + "]",document));
      break;
    case "integer":
      if (!Number.isSafeInteger(value) || value < (schema.minimum ?? -Infinity) || value > (schema.maximum ?? Infinity)) fail();
      break;
    case "string":
      if (typeof value !== "string" || value.length < (schema.minLength ?? 0) || value.length > (schema.maxLength ?? Infinity)) fail();
      if (schema.pattern && !new RegExp(schema.pattern).test(value)) fail();
      break;
    case "null": if (value !== null) fail(); break;
    case "boolean": if (typeof value !== "boolean") fail();
  }
}

function validateHost(host) {
  validate(load("config/schemas/host-v2.json"), host);
  const { defaultApp, documentApp, profiles } = host.paths;
  const relative = s => s.split(/[\\/]/).every(part => part && part !== "." && part !== ".." && !/[<>:"|?*%]|[ .]$/.test(part));
  if (!relative(defaultApp) || /[\\/]/.test(defaultApp) || !relative(documentApp) || profiles.startsWith("\\\\")) {
    throw Error("Invalid application or profile directory");
  }
}

function validateBundle(manifest) {
  validate(load("config/schemas/app-v1.json"), manifest);
  if (manifest.hostApi !== load("config/bridge.json").version) throw Error("Incompatible hostApi");
  const files = manifest.assets || [];
  if (!files.includes("app.json") || !files.includes(manifest.entry)) throw Error("Missing bundled entry or manifest");
  for (const file of files) {
    if (!file.split("/").every(p => /^[\w.-]+$/.test(p) && !p.endsWith("."))) throw Error("Invalid bundled path");
    if (!fs.statSync(path.join(root, "web", file)).isFile()) throw Error("Missing asset: " + file);
  }
  const html = fs.readFileSync(path.join(root, "web", manifest.entry), "utf8");
  for (const [, ref] of html.matchAll(/<(?:script|link)\b[^>]*?\s(?:src|href)="([^"]+)"/g)) {
    const asset = path.posix.join(path.posix.dirname(manifest.entry), ref);
    if (!files.includes(asset)) throw Error("Missing script or stylesheet: " + asset);
  }
}
module.exports = { load, validate, validateHost, validateBundle };
