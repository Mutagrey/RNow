"use strict";
const ui = document.querySelector("main"), sessions = new Map();
const control = k => ui.querySelector("[data-chat-" + k + "]");
let current, ws;
function startSession() {
  const id = crypto.randomUUID();
  sessions.set(id,{id,name:"Чат " + (sessions.size+1),messages:[],model:"local-small",run:null});
  current = id; render();
}
function render() {
  const s = sessions.get(current); ui.dataset.session = s.id; ui.dataset.streaming = String(!!s.run);
  const nav = ui.querySelector("nav"); nav.replaceChildren();
  for (const item of sessions.values()) {
    const b = document.createElement("button"); b.dataset.chatSession = item.id; b.dataset.id=item.id; b.setAttribute("aria-current",String(item.id===current)); b.textContent = item.name;
    b.onclick = () => { current = item.id; render(); }; nav.append(b);
  }
  control("model").value = s.model;
  const history = document.getElementById("messages"); history.replaceChildren();
  for (const msg of s.messages) { const p = document.createElement("p"); p.dataset.chatMessage = msg.role; p.textContent = msg.text; history.append(p); }
  control("send").disabled = !!s.run || ws?.readyState !== WebSocket.OPEN;
  control("stop").disabled = !s.run;
}
document.getElementById("login").onclick = () => {
  document.getElementById("login").hidden = true;
  ws = new WebSocket("ws://" + location.host + "/chat");
  ws.onopen = () => { ui.hidden = false; ui.setAttribute("data-rnow-chat",""); startSession(); };
  ws.onmessage = event => {
    const m = JSON.parse(event.data), s = sessions.get(m.session);
    if (!s || s.run !== m.run) return;
    s.messages.at(-1).text += m.delta || ""; if (m.done) s.run = null;
    if (current === s.id) render();
  };
  ws.onclose = () => { for (const s of sessions.values()) s.run = null; if (current) render(); };
};
control("new").onclick = startSession;
control("model").onchange = () => { sessions.get(current).model = control("model").value; };
control("send").onclick = () => {
  const s = sessions.get(current), value = control("composer").value;
  if (s.run || !value.trim()) return;
  control("composer").value = ""; s.run = crypto.randomUUID();
  s.messages.push({role:"user",text:value},{role:"assistant",text:""});
  ws.send(JSON.stringify({op:"send",session:s.id,run:s.run,text:value,model:s.model})); render();
};
control("stop").onclick = () => {
  const s = sessions.get(current); if (!s.run) return;
  ws.send(JSON.stringify({op:"stop",session:s.id,run:s.run})); s.run = null; render();
};
