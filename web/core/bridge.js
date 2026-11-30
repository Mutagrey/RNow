/* Transport only. No DOM, native calls, retries, or automatic initialization. */
(function (global) {
  "use strict";
  const PROTOCOL_VERSION = 1;
  const DEFAULT_MAX_MESSAGE_CHARS = 1048576;
  const DEFAULT_MAX_PENDING = 32;
  const hasOwn = function (value, key) { return Object.prototype.hasOwnProperty.call(value, key); };

  function rpcError(code, message) {
    const error = new Error(message);
    error.code = code;
    return error;
  }
  function positiveInteger(value, fallback, name) {
    if (value === undefined) return fallback;
    if (!Number.isSafeInteger(value) || value < 1) throw new TypeError("Invalid " + name + ".");
    return value;
  }

  // Adapted from RNAssistant acceptBridgeContract. See docs/ORIGINS.md.
  function acceptCommands(info) {
    if (!info || !hasOwn(info, "commands")) return null;
    if (info.protocolVersion !== PROTOCOL_VERSION || !Array.isArray(info.commands)) {
      throw rpcError("PROTOCOL_ERROR", "Некорректный каталог команд хоста.");
    }
    const operations = Object.create(null);
    for (const operation of info.commands) {
      if (!operation || typeof operation.name !== "string" || !operation.name || operations[operation.name] ||
          typeof operation.permission !== "string" || typeof operation.mutates !== "boolean" ||
          typeof operation.cancellable !== "boolean") {
        throw rpcError("PROTOCOL_ERROR", "Некорректное описание команды хоста.");
      }
      operations[operation.name] = true;
    }
    if (!operations["app.info"]) throw rpcError("PROTOCOL_ERROR", "В каталоге нет app.info.");
    return operations;
  }

  function createRpcClient(transport, options) {
    options = options || {};
    const pending = new Map();
    const setTimer = options.setTimer || global.setTimeout.bind(global);
    const clearTimer = options.clearTimer || global.clearTimeout.bind(global);
    const now = options.now || Date.now;
    const timeoutMs = positiveInteger(options.timeoutMs, 15000, "timeout");
    const prefix = options.prefix || (Date.now().toString(36) + "-" + Math.random().toString(36).slice(2));
    let maxMessageChars = positiveInteger(options.maxMessageChars, DEFAULT_MAX_MESSAGE_CHARS, "message limit");
    let maxPending = positiveInteger(options.maxPending, DEFAULT_MAX_PENDING, "pending limit");
    let maxRequests = positiveInteger(options.maxRequestsPerPage, 4096, "request budget");
    let sessionId = null;
    let pageId = null;
    let commands = null;
    let latestHandshake = null;
    let sequence = 0;
    let closed = false;
    const available = !!transport && typeof transport.postMessage === "function" &&
      typeof transport.addEventListener === "function" && typeof transport.removeEventListener === "function";

    // Observability is metadata only. An inspector must never break delivery.
    function notify(name, details) {
      if (typeof options[name] === "function") {
        try { options[name](Object.freeze(details)); } catch (_) { /* Observer is isolated. */ }
      }
    }
    // Adapted from RNAssistant takeBridgePending, including our AbortSignal cleanup.
    function takePending(id) {
      const task = pending.get(id);
      if (!task) return null;
      pending.delete(id);
      clearTimer(task.timer);
      if (task.signal) task.signal.removeEventListener("abort", task.abort);
      return task;
    }
    function settle(id, result, error) {
      const task = takePending(id);
      if (!task) return;
      if (!error && task.method === "app.info") {
        try {
          if (id !== latestHandshake) throw rpcError("STALE_SESSION", "Ответ от предыдущего подключения.");
          const nextCommands = acceptCommands(result);
          const nextSession = result && typeof result.sessionId === "string" ? result.sessionId : null;
          const nextPage = result && typeof result.pageId === "string" ? result.pageId : null;
          if (sessionId !== null && (nextPage !== pageId || nextSession !== sessionId)) {
            for (const [key, other] of pending) {
              if (other.method !== "app.info") settle(key, null, rpcError("STALE_SESSION", "Страница хоста сменилась."));
            }
          }
          commands = nextCommands;
          sessionId = nextSession;
          pageId = nextPage;
        } catch (failure) { error = failure; }
      }
      notify("onResponse", { id: id, method: task.method, durationMs: Math.max(0, now() - task.started),
        status: error ? "error" : "ok", code: error ? error.code : "OK" });
      if (error) task.reject(error); else task.resolve(result);
    }
    function receive(event) {
      const message = event && event.data;
      if (!message || typeof message !== "object" || Array.isArray(message)) return;
      if (!hasOwn(message, "id") && typeof message.event === "string") {
        if (message.v === undefined || message.v === PROTOCOL_VERSION) notify("onEvent", message);
        return;
      }
      if (typeof message.id !== "string" || !pending.has(message.id)) return;
      if (message.v !== undefined && message.v !== PROTOCOL_VERSION) {
        settle(message.id, null, rpcError("PROTOCOL_ERROR", "Версия протокола ответа не поддерживается."));
        return;
      }
      if (hasOwn(message, "event")) {
        settle(message.id, null, rpcError("PROTOCOL_ERROR", "Ответ одновременно содержит event и id."));
        return;
      }
      try {
        if (JSON.stringify(message).length > maxMessageChars) {
          settle(message.id, null, rpcError("LIMIT_EXCEEDED", "Ответ Excel превышает лимит сообщения."));
          return;
        }
      } catch (_) {
        settle(message.id, null, rpcError("PROTOCOL_ERROR", "Ответ нельзя представить как JSON."));
        return;
      }
      if (message.ok === true && hasOwn(message, "result") && !hasOwn(message, "error")) {
        settle(message.id, message.result, null);
      } else if (message.ok === false && message.error && typeof message.error.code === "string" &&
                 typeof message.error.message === "string" && !hasOwn(message, "result")) {
        settle(message.id, null, rpcError(message.error.code, message.error.message));
      } else {
        settle(message.id, null, rpcError("PROTOCOL_ERROR", "Ответ Excel не соответствует формату протокола."));
      }
    }
    if (available) transport.addEventListener("message", receive);

    return Object.freeze({
      request: function (method, parameters, requestOptions) {
        if (closed) return Promise.reject(rpcError("CLIENT_CLOSED", "Соединение уже закрыто."));
        if (!available) return Promise.reject(rpcError("NO_HOST", "Откройте приложение из надстройки Excel. В обычном браузере мост недоступен."));
        if (sequence >= maxRequests) return Promise.reject(rpcError("SESSION_LIMIT", "Лимит запросов страницы исчерпан. Закройте и снова откройте приложение."));
        if (pending.size >= maxPending) return Promise.reject(rpcError("BUSY", "Очередь запросов заполнена. Дождитесь ответа Excel."));
        if (typeof method !== "string" || !method || method.length > 80 || !parameters || typeof parameters !== "object" || Array.isArray(parameters)) {
          return Promise.reject(rpcError("INVALID_REQUEST", "Метод должен быть строкой, а params — объектом."));
        }
        if (commands && !commands[method]) return Promise.reject(rpcError("METHOD_NOT_FOUND", "Хост не объявил команду " + method));
        const signal = requestOptions && requestOptions.signal;
        if (signal && (typeof signal.aborted !== "boolean" || typeof signal.addEventListener !== "function" ||
                       typeof signal.removeEventListener !== "function")) {
          return Promise.reject(rpcError("INVALID_REQUEST", "Ожидался AbortSignal."));
        }
        if (signal && signal.aborted) return Promise.reject(rpcError("ABORTED", "Запрос отменён до отправки."));
        const id = prefix + "-" + (++sequence);
        let wire;
        try {
          const envelope = { v: PROTOCOL_VERSION, id: id, method: method, params: parameters };
          if (method !== "app.info" && sessionId !== null && pageId !== null) {
            envelope.sessionId = sessionId;
            envelope.pageId = pageId;
          }
          wire = JSON.stringify(envelope);
          if (wire.length > maxMessageChars) return Promise.reject(rpcError("LIMIT_EXCEEDED", "Запрос превышает лимит сообщения. Уменьшите диапазон."));
        } catch (error) {
          return Promise.reject(rpcError("INVALID_REQUEST", "Запрос нельзя преобразовать в JSON: " + error.message));
        }
        return new Promise(function (resolve, reject) {
          const started = now();
          const timer = setTimer(function () {
            settle(id, null, rpcError("TIMEOUT", "Excel не ответил вовремя. Запрос не отменён и мог выполниться; перед повторной записью перечитайте диапазон."));
          }, timeoutMs);
          const abort = () => settle(id, null, rpcError("ABORTED", "Ожидание отменено. Отправленная операция могла выполниться."));
          pending.set(id, { resolve, reject, timer, method, started, signal, abort });
          if (method === "app.info") latestHandshake = id;
          if (signal) signal.addEventListener("abort", abort, { once: true });
          notify("onRequest", { id: id, method: method, started: started, requestChars: wire.length, status: "pending" });
          if (!pending.has(id)) return;
          try { transport.postMessage(JSON.parse(wire)); }
          catch (error) { settle(id, null, rpcError("TRANSPORT_ERROR", "Не удалось отправить запрос: " + error.message)); }
        });
      },
      setMaxMessageChars: function (value) { if (value === undefined) throw new TypeError("Missing message limit."); maxMessageChars = positiveInteger(value, undefined, "message limit"); },
      setMaxPending: function (value) { if (value === undefined) throw new TypeError("Missing pending limit."); maxPending = positiveInteger(value, undefined, "pending limit"); },
      setMaxRequestsPerPage: function (value) { if (value === undefined) throw new TypeError("Missing request budget."); maxRequests = positiveInteger(value, undefined, "request budget"); },
      dispose: function () {
        if (closed) return;
        closed = true;
        if (available) transport.removeEventListener("message", receive);
        for (const id of Array.from(pending.keys())) settle(id, null, rpcError("CLIENT_CLOSED", "Соединение закрыто до получения ответа."));
      },
      pendingCount: function () { return pending.size; }
    });
  }
  global.RNBridge = Object.freeze({ protocolVersion: PROTOCOL_VERSION, createClient: createRpcClient });
})(typeof window !== "undefined" ? window : globalThis);
