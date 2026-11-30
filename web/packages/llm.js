(function (root, factory) {
  "use strict";
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowLlmService = api;
})(typeof window === "undefined" ? globalThis : window, function () {
  "use strict";
  function error(code, message) {
    const result = new Error(message); result.code = code; return result;
  }
  function aborted() { return error("ABORTED", "LLM request was cancelled; cancellation does not roll back provider activity."); }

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

  function createService(environment) {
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
  }
  return createService;
});
