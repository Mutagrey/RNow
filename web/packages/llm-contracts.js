(function (root, factory) {
  "use strict";
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowLlmContracts = api;
})(typeof window === "undefined" ? globalThis : window, function () {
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
  return () => ({ exports: Object.freeze({ normalizeRequest, normalizeResponse }) });
});
