"use strict";
// A composition example for trusted packages. The Office app does not preload it.
const contracts = require("../web/packages/llm-contracts.js");
const service = require("../web/packages/llm.js");
const assistant = require("../web/plugins/text-assistant/plugin.js");

function error(code, message) {
  const result = new Error(message); result.code = code; return result;
}
function object(value) { return !!value && typeof value === "object" && !Array.isArray(value); }
function registerLlm(registry, catalog) {
  const expected = { "platform.llm.contracts": "library", "platform.llm": "service", "example.text-assistant": "plugin" };
  if (!object(catalog) || catalog.schemaVersion !== 1 || !Array.isArray(catalog.packages) || catalog.packages.length !== 3)
    throw error("PACKAGE_CATALOG_INVALID", "A complete external LLM package catalog is required.");
  const declarations = new Map();
  for (const manifest of catalog.packages) {
    if (!object(manifest) || !Object.prototype.hasOwnProperty.call(expected, manifest.id) ||
        manifest.kind !== expected[manifest.id] || declarations.has(manifest.id))
      throw error("PACKAGE_CATALOG_INVALID", "Unknown, duplicate or incorrectly classified LLM package.");
    declarations.set(manifest.id, manifest);
  }
  for (const [consumer, dependency] of [["platform.llm", "platform.llm.contracts"], ["example.text-assistant", "platform.llm"]]) {
    const manifest = declarations.get(consumer);
    if (!object(manifest.dependencies) || manifest.dependencies[dependency] !== declarations.get(dependency).version)
      throw error("PACKAGE_CATALOG_INVALID", "The LLM package dependency must pin the catalog's exact version.");
  }
  const factories = { "platform.llm.contracts": contracts, "platform.llm": service, "example.text-assistant": assistant };
  for (const descriptor of catalog.packages) registry.register(descriptor, factories[descriptor.id]);
}

module.exports = { registerLlm };
