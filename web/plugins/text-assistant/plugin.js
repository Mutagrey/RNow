(function (root, factory) {
  "use strict";
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowTextAssistant = api;
})(typeof window === "undefined" ? globalThis : window, function () {
  "use strict";
  function createAssistant(environment) {
    const llm = environment.imports["platform.llm"];
    return { exports: Object.freeze({
      summarize: async function (text, configuration, options) {
        const response = await llm.generate({ provider: configuration.provider, model: configuration.model,
          messages: [{ role: "system", content: "Summarize the supplied text faithfully and concisely." },
            { role: "user", content: text }], maxOutputTokens: 1024 }, options);
        return response.text;
      }
    }) };
  }
  return createAssistant;
});
