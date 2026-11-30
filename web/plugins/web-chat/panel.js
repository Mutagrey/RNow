(() => {
  "use strict";
  const $ = id => document.getElementById(id);
  let session = "", watching = 0;
  const call = (name, args = {}) => RNPlugin.call("chat." + name, args);
  function paint(s) {
    session = s.session;
    $("sessions").replaceChildren(...s.sessions.map(v => new Option(v.name, v.id, false, v.id === session)));
    $("model").replaceChildren(...s.models.map(v => new Option(v, v, false, v === s.model)));
    $("history").textContent = s.messages.map(m => (m.role === "user" ? "Вы" : "Ответ") + "\n" + m.text).join("\n\n");
    $("state").textContent = s.streaming ? "Ответ формируется…" : "Подключено";
  }
  async function snapshot() { paint(await call("snapshot")); }
  function event(id, type, job) { $(id)[type] = async () => { try { await job(); } catch (e) { $("state").textContent = e.message; } }; }
  event("connect","onclick", async () => { await call("open"); $("state").textContent = "Войдите в окне сайта, затем нажмите «Обновить»."; });
  event("refresh","onclick", snapshot);
  event("new","onclick", async () => { watching++; await call("new"); await snapshot(); });
  event("sessions","onchange", async () => { watching++; await call("select",{value:$("sessions").value}); await snapshot(); });
  event("model","onchange", async () => { await call("model",{value:$("model").value,session}); await snapshot(); });
  event("stop","onclick", async () => { watching++; await call("stop",{session}); await snapshot(); });
  event("send","onclick", async () => {
    const mine = ++watching;
    const value = $("message").value;
    if (!value.trim()) return;
    $("send").disabled = true;
    try {
      await call("send",{value,session}); $("message").value = "";
      for (let i = 0; i < 240 && watching === mine; i++) {
        const s = await call("snapshot", {session});
        if (watching !== mine) break;
        paint(s);
        if (!s.streaming && s.messages.at(-1)?.role === "assistant") break;
        await new Promise(r => setTimeout(r, 300));
      }
    } finally { $("send").disabled = false; }
  });
})();
