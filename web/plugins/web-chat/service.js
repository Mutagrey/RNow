(function (root, build) {
  const api = build();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowChat = api;
})(globalThis, function () {
  "use strict";
  const sleep = (ms, signal) => new Promise((done, reject) => {
    signal.throwIfAborted();
    const onAbort = () => { clearTimeout(timer); reject(signal.reason); };
    const timer = setTimeout(() => { signal.removeEventListener("abort", onAbort); done(); }, ms);
    signal.addEventListener("abort", onAbort, { once: true });
  });
  function create(client, origin, { interval = 250 } = {}) {
    const scope = new AbortController();
    let active, chatId, opening, generation = 0, serial = Promise.resolve();
    function enqueue(work) { const next = serial.then(work); serial = next.catch(() => {}); return next; }
    function action(name, value = "", session = "", signal = scope.signal) {
      return enqueue(async () => {
        signal.throwIfAborted();
        const { ticket } = await client.request("chat.action", { action: name, value, session, chatId });
        let reply;
        for (let i = 0; i < 60; i++) {
          signal.throwIfAborted();
          reply = await client.request("chat.result", { ticket, chatId });
          if (!reply.pending) break;
          await sleep(interval, signal);
        }
        signal.throwIfAborted();
        if (reply.pending) throw Error("Веб-чат не ответил вовремя.");
        if (!reply.value?.ok) throw Object.assign(Error(reply.value?.code || "CHAT_ERROR"), { code: reply.value?.code });
        return reply.value;
      });
    }
    function cancel() { generation++; active?.abort(); }
    async function send(text, session, update, caller) {
      cancel();
      const mine = generation;
      const run = active = new AbortController();
      const signal = AbortSignal.any([scope.signal, run.signal, caller].filter(Boolean));
      try {
        const before = await action("snapshot", "", session, signal);
        if (before.streaming) throw Error("Ответ уже формируется.");
        const previous = JSON.stringify(before.messages);
        await action("send", text, session, signal);
        for (let i = 0; i < 240; i++) {
          await sleep(interval, signal);
          const snapshot = await action("snapshot", "", session, signal);
          if (mine !== generation) throw new DOMException("Отменено", "AbortError");
          update?.(snapshot);
          if (!snapshot.streaming && snapshot.messages.at(-1)?.role === "assistant" &&
              JSON.stringify(snapshot.messages) !== previous) return snapshot.messages.at(-1).text;
        }
        throw Error("Истекло время ожидания ответа.");
      } finally { if (active === run) active = null; }
    }
    return { async open() {
      scope.signal.throwIfAborted();
      if (!opening) opening = client.request("chat.open",{origin}).then(reply => { chatId = reply.chatId; }).catch(e => { opening = null; throw e; });
      await opening;
    },
      action, send, cancel,
      async stop(session) { cancel(); return action("stop", "", session); },
      async select(id) { cancel(); return action("select", id); },
      async dispose() { cancel(); scope.abort(); if (opening) await opening.catch(() => {}); if (chatId) { const id = chatId; chatId = null; await client.request("chat.close",{chatId:id}); } }
    };
  }
  return { create };
});
