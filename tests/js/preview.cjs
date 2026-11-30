"use strict";
// Exercises the actual inline UI script against a small DOM substitute.
// This does not render CSS, connect Office or exercise WebView2 native APIs.
const fs = require("node:fs");
const vm = require("node:vm");
const path = require("node:path");
const assert = require("node:assert/strict");
const html = fs.readFileSync(path.join(__dirname, "../../prototypes/workspace/index.html"), "utf8");
const script = html.split("<script>")[1].split("</script>")[0];

class Element {
  constructor(tag = "div") {
    Object.assign(this, { tagName: tag.toUpperCase(), children: [], listeners: {}, attributes: {},
      dataset: {}, style: {}, value: "", disabled: false, hidden: false, open: false, _text: "" });
  }
  set textContent(value) { this._text = String(value); this.children = []; }
  get textContent() { return this._text + this.children.map(n => n.textContent || "").join(""); }
  append(...nodes) { for (const node of nodes) { node.parent = this; this.children.push(node); } }
  prepend(...nodes) { for (const node of nodes.reverse()) { node.parent = this; this.children.unshift(node); } }
  replaceChildren(...nodes) { this._text = ""; this.children = []; this.append(...nodes); }
  setAttribute(k, v) { this.attributes[k] = String(v); }
  addEventListener(name, fn) { (this.listeners[name] ||= []).push(fn); }
  emit(name, event = {}) { if (!event.target) event.target = this; for (const fn of this.listeners[name] || []) fn(event); }
  dispatchEvent(event) { this.emit(event.type, event); }
  click() { if (!this.disabled) this.emit("click"); }
  showModal() { this.open = true; }
  close() { this.open = false; }
  focus() {} select() {}
  querySelector(tag) { return descendants(this).find(n => n.tagName === tag.toUpperCase()) || null; }
  setRangeText(text, a, b) { this.value = this.value.slice(0, a) + text + this.value.slice(b); }
}
function descendants(node) { return node.children.flatMap(n => [n, ...descendants(n)]); }
function boot(store = new Map()) {
  const nodes = new Map();
  for (const match of html.matchAll(/<([a-z][a-z0-9]*)\b[^>]*\bid="([^"]+)"[^>]*>/gi)) {
    const n = new Element(match[1]); n.id = match[2]; nodes.set(n.id, n);
  }
  const doc = new Element("document"); doc.documentElement = new Element("html");
  doc.getElementById = id => nodes.get(id) || [...nodes.values()].flatMap(descendants).find(n => n.id === id) || null;
  doc.createElement = tag => new Element(tag);
  doc.createElementNS = (namespaceURI, tag) => Object.assign(new Element(tag), { namespaceURI });
  let storageBlocked = false;
  const localStorage = { getItem: k => store.get(k) || null, setItem(k, v) {
    if (storageBlocked) throw Error("quota"); store.set(k, v);
  } };
  const win = new Element("window");
  vm.runInNewContext(script, { document: doc, window: win, localStorage, TextEncoder, console,
    setTimeout: () => 1, clearTimeout: () => {}, Event: class { constructor(type) { this.type = type; } } }, { filename: "preview/index.html" });
  function get(id) { const found = doc.getElementById(id); assert.ok(found, "missing UI ID: " + id); return found; }
  function findButton(label, root = get("content")) {
    const found = descendants(root).find(n => n.tagName === "BUTTON" && (n.textContent.trim() === label || n.attributes["aria-label"] === label));
    assert.ok(found, "missing button " + label); return found;
  }
  function nav(label) { findButton(label, get("nav")).click(); }
  return { get, findButton, nav, doc, win, store, blocked: value => { storageBlocked = value; },
    edit(text) { const editor = get("code-editor"); editor.value = text; editor.emit("input"); } };
}
let passed = 0;
function test(name, fn) { fn(); console.log("PASS " + name); passed++; }

test("Boot uses only demo data and displays an editable file", () => {
  const h = boot();
  assert.match(h.get("code-editor").value, /сценарий|Сценарий/);
  assert.match(h.get("footer-host").textContent, /симуляция/);
  assert.equal(h.get("save-file").disabled, true);
  assert.ok(!/innerHTML|eval\(|new Function\(/.test(script));
  assert.match(html, /connect-src 'none'/);
});
test("Catalog and libraries expose roles, fixed versions and honest planned states", () => {
  const h = boot(); h.nav("Библиотеки");
  assert.match(h.get("content").textContent, /platform\.llm/);
  assert.match(h.get("content").textContent, /Не установлена/);
  h.nav("Приложения");
  assert.match(h.get("content").textContent, /Рабочий чат/);
  assert.match(h.get("content").textContent, /Запланировано/);
});
test("Saving a draft persists its text across a fresh page instance", () => {
  const h = boot(); h.edit("// новое содержимое\n");
  assert.equal(h.get("save-file").disabled, false);
  h.get("save-file").click();
  assert.equal(h.get("save-file").disabled, true);
  assert.equal(boot(h.store).get("code-editor").value, "// новое содержимое\n");
});
test("Storage failure keeps an unsaved draft and never reports successful save", () => {
  const h = boot(); const original = h.get("code-editor").value;
  h.edit("// ещё не сохранено\n"); h.blocked(true); h.get("save-file").click();
  assert.match(h.get("toast").textContent, /не удалось/);
  assert.equal(h.get("save-file").disabled, false);
  assert.equal(h.get("code-editor").value, "// ещё не сохранено\n");
  assert.equal(boot(h.store).get("code-editor").value, original);
});
test("Closing a dirty tab requires a choice and cancel retains the draft", () => {
  const h = boot(); h.edit("// несохранённое\n");
  const close = descendants(h.get("tabs")).find(n => n.attributes["aria-label"] === "Закрыть workflow.js");
  close.click(); assert.equal(h.get("detail-dialog").open, true);
  h.findButton("Оставить", h.get("detail-actions")).click();
  assert.equal(h.get("code-editor").value, "// несохранённое\n");
  close.click(); h.findButton("Не сохранять", h.get("detail-actions")).click();
  assert.match(h.get("code-editor").value, /<!doctype html>/);
});
test("Word simulation honestly marks an Excel-only app incompatible", () => {
  const h = boot(); h.nav("Приложения");
  const select = h.get("host-select"); select.value = "word"; select.emit("change");
  assert.match(h.get("host-note").textContent, /запланирован/);
  h.findButton("Проверить требования", h.get("inspector-content")).click();
  assert.match(h.get("detail-body").textContent, /Несовместимо с хостом/);
  assert.match(h.get("detail-body").textContent, /требует Excel/);
});
test("Saved session survives reload and restoring another one retains in-memory drafts", () => {
  const h = boot(); h.edit("// черновик в памяти\n");
  h.findButton("Сохранить сессию").click();
  h.nav("Сессии"); assert.match(h.get("content").textContent, /Рабочая сессия 1/);
  const restored = boot(h.store); restored.nav("Сессии");
  assert.match(restored.get("content").textContent, /Рабочая сессия 1/);
  const demoWord = descendants(h.get("content")).find(n => n.className === "session-card" && /Черновик заметок/.test(n.textContent));
  h.findButton("Открыть", demoWord).click();
  assert.match(h.get("code-editor").value, /# Моя мастерская/);
  const workflow = descendants(h.get("tree")).find(n => n.tagName === "BUTTON" && /workflow\.js/.test(n.textContent));
  workflow.click(); assert.equal(h.get("code-editor").value, "// черновик в памяти\n");
});
test("New file validation rejects traversal and can create a valid demo file", () => {
  const h = boot(); h.get("new-file").click();
  const input = descendants(h.get("detail-body")).find(n => n.tagName === "INPUT");
  input.value = "../escape.js"; h.findButton("Создать", h.get("detail-actions")).click();
  assert.equal(h.get("detail-dialog").open, true);
  input.value = "new-note.md"; h.findButton("Создать", h.get("detail-actions")).click();
  assert.equal(h.get("detail-dialog").open, false);
  assert.equal(h.get("code-editor").attributes["aria-label"], "Исходный текст new-note.md");
});
test("Command palette filters files and opens a selected one", () => {
  const h = boot(); h.get("command-open").click();
  const input = h.get("palette-input"); input.value = "plugin.json"; input.emit("input");
  const command = h.get("palette-list").querySelector("button"); command.click();
  assert.equal(h.get("palette").open, false);
  assert.match(h.get("code-editor").value, /local.selection-summary/);
});
console.log("\n" + passed + " preview behavior tests passed; DOM substituted, CSS/native runtime untested.");
