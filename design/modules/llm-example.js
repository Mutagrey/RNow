/* A shared LLM service contract. No provider, network client or API key is bundled. */
(function (root, createApi) {
  "use strict";
  const api = createApi();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNExamplePackages = api;
})(typeof window !== "undefined" ? window : globalThis, function () {
  "use strict";

  function error(code, message) {
    const result = new Error(message); result.code = code; return result;
  }
  function object(value) { return !!value && typeof value === "object" && !Array.isArray(value); }
  function allowedKeys(value, keys, label) {
    if (!object(value) || Object.keys(value).some(key => !keys.includes(key))) {
      throw error("LLM_CONTRACT_INVALID", "Invalid " + label + " fields.");
    }
  }
  function nonempty(value, max) { return typeof value === "string" && value.trim().length > 0 && value.length <= max; }
  function aborted() { return error("ABORTED", "LLM request was cancelled; cancellation does not roll back provider activity."); }

  function normalizeRequest(value) {
    allowedKeys(value, ["provider", "model", "messages", "maxOutputTokens", "temperature"], "request");
    if (!nonempty(value.provider, 128) || !nonempty(value.model, 128) || !Array.isArray(value.messages) ||
        value.messages.length < 1 || value.messages.length > 128) throw error("LLM_CONTRACT_INVALID", "Provider, model and bounded messages are required.");
    let total = 0;
    const messages = value.messages.map(message => {
      allowedKeys(message, ["role", "content"], "message");
      if (!["system", "user", "assistant"].includes(message.role) || typeof message.content !== "string" ||
          message.content.length > 256000) throw error("LLM_CONTRACT_INVALID", "Only bounded text messages are supported by this example contract.");
      total += message.content.length;
      return Object.freeze({ role: message.role, content: message.content });
    });
    if (total > 512000) throw error("LLM_CONTRACT_INVALID", "Message text exceeds the example contract limit.");
    const request = { provider: value.provider, model: value.model, messages: Object.freeze(messages) };
    if (value.maxOutputTokens !== undefined) {
      if (!Number.isSafeInteger(value.maxOutputTokens) || value.maxOutputTokens < 1 || value.maxOutputTokens > 131072)
        throw error("LLM_CONTRACT_INVALID", "Invalid output token limit.");
      request.maxOutputTokens = value.maxOutputTokens;
    }
    if (value.temperature !== undefined) {
      if (!Number.isFinite(value.temperature) || value.temperature < 0 || value.temperature > 2)
        throw error("LLM_CONTRACT_INVALID", "Invalid temperature.");
      request.temperature = value.temperature;
    }
    return Object.freeze(request);
  }

  function normalizeResponse(value) {
    allowedKeys(value, ["text", "finishReason", "usage", "requestId"], "response");
    if (typeof value.text !== "string" || value.text.length > 1048576 || !nonempty(value.finishReason, 80))
      throw error("LLM_CONTRACT_INVALID", "Provider adapter returned an invalid text response.");
    const response = { text: value.text, finishReason: value.finishReason };
    if (value.requestId !== undefined) {
      if (!nonempty(value.requestId, 256)) throw error("LLM_CONTRACT_INVALID", "Invalid provider request id.");
      response.requestId = value.requestId;
    }
    if (value.usage !== undefined) {
      allowedKeys(value.usage, ["inputTokens", "outputTokens", "totalTokens"], "usage");
      const usage = {};
      for (const name of Object.keys(value.usage)) {
        if (!Number.isSafeInteger(value.usage[name]) || value.usage[name] < 0) throw error("LLM_CONTRACT_INVALID", "Invalid usage counter.");
        usage[name] = value.usage[name];
      }
      response.usage = Object.freeze(usage);
    }
    return Object.freeze(response);
  }

  function linkCancellation(signals) {
    const controller = new AbortController(), releases = [];
    const actual = signals.filter(Boolean);
    for (const signal of actual) {
      if (typeof signal.aborted !== "boolean" || typeof signal.addEventListener !== "function" || typeof signal.removeEventListener !== "function")
        throw error("LLM_CONTRACT_INVALID", "Cancellation must be an AbortSignal.");
    }
    for (const signal of actual) {
      const abort = () => controller.abort();
      if (signal.aborted) abort();
      else { signal.addEventListener("abort", abort, { once: true }); releases.push(() => signal.removeEventListener("abort", abort)); }
    }
    return { signal: controller.signal, release: () => releases.forEach(release => release()) };
  }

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
    const factories = Object.create(null);
    factories["platform.llm.contracts"] = () => ({
      exports: Object.freeze({ normalizeRequest: normalizeRequest, normalizeResponse: normalizeResponse })
    });

    factories["platform.llm"] = environment => {
      const contracts = environment.imports["platform.llm.contracts"];
      const transport = environment.context.llmTransport;
      const available = !!transport && typeof transport.generate === "function";
      const active = new Set();
      let closed = false;
      function generate(input, options) {
        const task = (async () => {
          if (closed || environment.signal.aborted) throw error("SERVICE_CLOSED", "LLM service is closed.");
          if (!available) throw error("LLM_TRANSPORT_UNAVAILABLE", "No permitted LLM transport is configured in this host.");
          const request = contracts.normalizeRequest(input);
          const cancellation = linkCancellation([environment.signal, options && options.signal]);
          try {
            if (cancellation.signal.aborted) throw aborted();
            const result = await transport.generate(request, { signal: cancellation.signal });
            if (cancellation.signal.aborted) throw aborted();
            return contracts.normalizeResponse(result);
          } finally { cancellation.release(); }
        })();
        active.add(task);
        task.then(() => active.delete(task), () => active.delete(task));
        return task;
      }
      return {
        exports: Object.freeze({ available: available, generate: generate }),
        dispose: async () => { closed = true; await Promise.allSettled(Array.from(active)); }
      };
    };

    factories["example.text-assistant"] = environment => {
      const llm = environment.imports["platform.llm"];
      return { exports: Object.freeze({
        summarize: async function (text, configuration, options) {
          const response = await llm.generate({ provider: configuration.provider, model: configuration.model,
            messages: [{ role: "system", content: "Summarize the supplied text faithfully and concisely." },
              { role: "user", content: text }], maxOutputTokens: 1024 }, options);
          return response.text;
        }
      }) };
    };
    for (const manifest of catalog.packages) registry.register(manifest, factories[manifest.id]);
  }

  return Object.freeze({ registerLlm: registerLlm });
});
