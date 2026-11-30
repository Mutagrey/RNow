"use strict";

// This demo deliberately has no LLM backend. It never sends a network request.
const { createRegistry } = require("./package-registry.js");
const { registerLlm } = require("./llm-example.js");
const catalog = require("./llm-packages.json");

async function main() {
  const registry = createRegistry();
  registerLlm(registry, catalog);
  const target = { id: "example.text-assistant", version: "1.0.0" };
  console.log("Dependency order:", registry.plan(target).map(item => item.id + "@" + item.version).join(" -> "));
  const scope = registry.createScope({ context: {} });
  try {
    const plugin = await scope.resolve(target);
    await plugin.summarize("Example text", { provider: "configured-provider", model: "configured-model" });
  } catch (error) {
    if (error.code !== "LLM_TRANSPORT_UNAVAILABLE") throw error;
    console.log(error.code + ": " + error.message);
  } finally { await scope.dispose(); }
  console.log("Scope:", scope.state);
}

main().catch(error => { console.error(error.code || error.name, error.message); process.exitCode = 1; });
