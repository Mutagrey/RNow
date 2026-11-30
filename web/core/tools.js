(function (root, build) {
  const api = build();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowTools = api;
})(globalThis, function () {
  "use strict";
  const fail = message => { throw new Error(message); };
  function check(schema, value) {
    if (schema.type === "object") {
      if (!value || typeof value !== "object" || Array.isArray(value)) fail("Ожидается объект.");
      for (const key of schema.required || []) if (!Object.hasOwn(value, key)) fail("Нет параметра " + key);
      for (const [key, child] of Object.entries(value)) {
        if (!Object.hasOwn(schema.properties, key)) fail("Неизвестный параметр " + key);
        check(schema.properties[key], child);
      }
    } else if (schema.type === "string") {
      if (typeof value !== "string" || value.length > (schema.maxLength ?? 100000)) fail("Недопустимая строка.");
      if (schema.enum && !schema.enum.includes(value)) fail("Неизвестное значение.");
    } else if (schema.type === "array") {
      if (!Array.isArray(value) || value.length > schema.maxItems) fail("Недопустимый массив.");
      for (const item of value) check(schema.items, item);
    } else if (Array.isArray(schema.type)) {
      if (!schema.type.includes(value === null ? "null" : typeof value)) fail("Ожидается значение ячейки.");
      if (typeof value === "number" && !Number.isFinite(value)) fail("Недопустимое число.");
    } else fail("Неизвестный тип схемы.");
  }
  function create(catalog, selected, providers, scopeSignal) {
    const allowed = new Map();
    for (const tool of catalog.tools) {
      if (selected.includes(tool.name) && Object.hasOwn(providers, tool.name))
        allowed.set(tool.name, tool);
    }
    return Object.freeze({
      describe: () => structuredClone([...allowed.values()]),
      async call(name, args, signal) {
        const tool = allowed.get(name);
        if (!tool) fail("Инструмент недоступен: " + name);
        const cancellation = AbortSignal.any([scopeSignal, signal].filter(Boolean));
        cancellation.throwIfAborted();
        const input = structuredClone(args);
        check(tool.inputSchema, input);
        const result = await providers[name](input, cancellation);
        cancellation.throwIfAborted();
        return result;
      }
    });
  }
  return { create };
});
