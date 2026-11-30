function chatControls(request) {
  "use strict";
  const reject = code => ({ ok: false, code });
  if (location.origin !== request.origin) return reject("ORIGIN_CHANGED");
  const ui = document.querySelector("[data-rnow-chat]");
  if (!ui) return reject("LOGIN_REQUIRED");
  const find = key => ui.querySelector("[data-chat-" + key + "]");
  const session = ui.dataset.session || "";
  if (request.session && session !== request.session) return reject("STALE_SESSION");
  const items = [...ui.querySelectorAll("[data-chat-session]")].slice(0, 100);
  if (request.action === "snapshot") {
    const model = find("model");
    return { ok: true, session, model: model?.value || "",
      models: [...(model?.options || [])].slice(0, 50).map(v => v.value.slice(0, 80)),
      sessions: items.map(el => ({ id: el.dataset.chatSession.slice(0, 96), name: el.textContent.slice(0, 120) })),
      messages: [...ui.querySelectorAll("[data-chat-message]")].slice(-16).map(el => ({
        role: el.dataset.chatMessage === "assistant" ? "assistant" : "user", text: el.textContent.slice(-4000)
      })), streaming: ui.dataset.streaming === "true" };
  }
  if (request.action === "new" || request.action === "stop") {
    const button = find(request.action);
    if (!button || button.disabled) return reject("CONTROL_UNAVAILABLE");
    button.click();
  } else if (request.action === "select") {
    const item = items.find(el => el.dataset.chatSession === request.value);
    if (!item) return reject("SESSION_NOT_FOUND");
    item.click();
  } else if (request.action === "model") {
    const model = find("model");
    if (!model || ![...model.options].some(o => o.value === request.value)) return reject("MODEL_NOT_FOUND");
    model.value = request.value; model.dispatchEvent(new Event("change", { bubbles: true }));
  } else if (request.action === "send") {
    const composer = find("composer"), button = find("send");
    if (!(composer instanceof HTMLTextAreaElement) || !button || !request.value || ui.dataset.streaming === "true")
      return reject("CONTROL_UNAVAILABLE");
    composer.value = request.value;
    composer.dispatchEvent(new Event("input", { bubbles: true }));
    if (button.disabled) return reject("CONTROL_UNAVAILABLE");
    button.click();
  } else return reject("UNKNOWN_ACTION");
  return { ok: true, session };
}
