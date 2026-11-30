/* Workbench chrome: view state, diagnostics and bounded request metadata. */
(function (global) {
  "use strict";
  const STORAGE_KEY = "rnow.layout.v1";
  const MAX_HISTORY = 100;
  function readLayout(storage) {
    try {
      const value = JSON.parse(storage.getItem(STORAGE_KEY) ?? storage.getItem("rn.shell.layout.v1"));
      if (value && typeof value === "object") return {
        theme: value.theme === "dark" ? "dark" : "light",
        navCollapsed: value.navCollapsed === true, inspectorCollapsed: value.inspectorCollapsed === true
      };
    } catch (_) { /* Storage can be disabled by policy. */ }
    return { theme: "light", navCollapsed: false, inspectorCollapsed: false };
  }
  function createHistory(limit) {
    const max = Number.isSafeInteger(limit) && limit > 0 ? limit : MAX_HISTORY;
    const entries = [];
    return {
      start: function (meta) {
        entries.unshift({ id: meta.id, method: meta.method, started: meta.started, status: "pending", requestChars: meta.requestChars });
        if (entries.length > max) entries.length = max;
      },
      finish: function (meta) {
        const entry = entries.find(function (item) { return item.id === meta.id; });
        if (entry) Object.assign(entry, { status: meta.status, code: meta.code, durationMs: meta.durationMs });
      },
      list: function () { return entries.map(function (item) { return Object.assign({}, item); }); },
      clear: function () { entries.length = 0; }
    };
  }
  function mount(document) {
    const el = function (id) { return document.getElementById(id); };
    let storage;
    try { storage = global.localStorage; } catch (_) { storage = null; }
    const layout = readLayout(storage);
    const history = createHistory();
    const views = ["data", "application", "help"];
    let currentView = "data";
    let info = null;
    function text(id, value) { const node = el(id); if (node) node.textContent = value === undefined || value === null || value === "" ? "—" : String(value); }
    function save() { try { storage.setItem(STORAGE_KEY, JSON.stringify(layout)); } catch (_) { /* Non-essential state. */ } }
    function applyLayout() {
      document.documentElement.dataset.theme = layout.theme;
      el("workbench").classList.toggle("nav-collapsed", layout.navCollapsed);
      el("workbench").classList.toggle("inspector-collapsed", layout.inspectorCollapsed);
      el("toggle-nav").setAttribute("aria-expanded", String(!layout.navCollapsed));
      el("toggle-inspector").setAttribute("aria-expanded", String(!layout.inspectorCollapsed));
      el("theme").setAttribute("aria-label", layout.theme === "dark" ? "Включить светлую тему" : "Включить тёмную тему");
      el("theme").title = layout.theme === "dark" ? "Светлая тема" : "Тёмная тема";
    }
    function selectView(name) {
      if (!views.includes(name)) return;
      currentView = name;
      views.forEach(function (value) {
        const selected = value === name;
        el("view-" + value).hidden = !selected;
        el("nav-" + value).classList.toggle("selected", selected);
        el("nav-" + value).setAttribute("aria-current", selected ? "page" : "false");
      });
      text("breadcrumb", { data: "Данные / Редактор диапазона", application: "Приложение / Контекст запуска", help: "Справка / Работа с оболочкой" }[name]);
    }
    function renderHistory() {
      const list = el("rpc-history");
      list.replaceChildren();
      const entries = history.list();
      el("rpc-empty").hidden = entries.length > 0;
      text("rpc-count", entries.length);
      for (const entry of entries) {
        const row = document.createElement("li");
        row.className = "rpc-row " + entry.status;
        const method = document.createElement("span");
        method.className = "rpc-method"; method.textContent = entry.method;
        const status = document.createElement("span");
        status.className = "rpc-time"; status.textContent = entry.status === "pending" ? "…" : Math.round(entry.durationMs) + " мс";
        const detail = document.createElement("span");
        detail.className = "rpc-detail"; detail.textContent = entry.status === "pending" ? "Ожидает ответа" : entry.code;
        row.append(method, status, detail); list.append(row);
      }
    }
    function updateInfo(value) {
      info = value;
      text("context-book", value.workbook);
      text("context-app", value.appName || value.name);
      text("context-arch", value.architecture ? "Excel " + value.architecture : "Не сообщено хостом");
      text("context-access", value.capabilities && value.capabilities.write === true ? "Чтение и запись" : value.capabilities && value.capabilities.read ? "Только чтение" : "Доступ отключён");
      text("info-name", value.appName || value.name);
      text("info-id", value.appId);
      text("info-version", value.version);
      text("info-architecture", value.architecture);
      text("info-protocol", value.protocolVersion || 1);
      text("info-source", { bundled: "Рядом с надстройкой", local: "LocalAppData", workspace: "Папка документа", selected: "Выбранная папка" }[value.sourceKind] || value.sourceKind);
      text("info-root", value.appRoot);
      text("info-book", value.workbook);
      text("info-mode", value.hostMode === "modeless" ? "Отдельное окно. Книга доступна для работы в Excel." : value.hostMode);
      text("info-read", value.capabilities && value.capabilities.read === false ? "Отключено" : "Разрешено");
      text("info-write", value.capabilities && value.capabilities.write === true ? "Разрешено" : "Отключено");
      text("info-limit", value.limits && value.limits.maxCells);
      text("info-profile", value.profileRoot);
    }
    function setError(message, code) {
      const box = el("last-error");
      box.hidden = !message;
      text("last-error-code", code || "ERROR");
      text("last-error-text", message);
    }
    function diagnosticText() {
      return ["RNow", "View: " + currentView,
        info ? JSON.stringify({ version: info.version, architecture: info.architecture, protocolVersion: info.protocolVersion,
          appId: info.appId, appRoot: info.appRoot, sourceKind: info.sourceKind, hostMode: info.hostMode,
          workbook: info.workbook, capabilities: info.capabilities }, null, 2) : "Host is disconnected.",
        "Last error: " + el("last-error-text").textContent,
        "RPC (metadata only):", JSON.stringify(history.list().slice(0, 20), null, 2)].join("\n");
    }
    views.forEach(function (name) { el("nav-" + name).addEventListener("click", function () { selectView(name); }); });
    el("toggle-nav").addEventListener("click", function () { layout.navCollapsed = !layout.navCollapsed; applyLayout(); save(); });
    el("toggle-inspector").addEventListener("click", function () { layout.inspectorCollapsed = !layout.inspectorCollapsed; applyLayout(); save(); });
    el("theme").addEventListener("click", function () { layout.theme = layout.theme === "light" ? "dark" : "light"; applyLayout(); save(); });
    el("clear-rpc").addEventListener("click", function () { history.clear(); renderHistory(); });
    el("show-diagnostics").addEventListener("click", function () {
      el("diagnostic-text").value = diagnosticText();
      el("diagnostic-dialog").showModal();
      el("diagnostic-text").focus(); el("diagnostic-text").select();
    });
    el("discard-accept").addEventListener("click", function () { el("discard-dialog").close("discard"); });
    el("discard-cancel").addEventListener("click", function () { el("discard-dialog").close("cancel"); });
    el("close-diagnostics").addEventListener("click", function () { el("diagnostic-dialog").close(); });
    el("open-help").addEventListener("click", function () { selectView("help"); });
    applyLayout(); selectView("data"); renderHistory();
    return Object.freeze({
      setInfo: updateInfo, setError: setError, selectView: selectView,
      onRequest: function (meta) { history.start(meta); renderHistory(); },
      onResponse: function (meta) { history.finish(meta); renderHistory(); },
      setRange: function (value) { text("context-range", value); },
      confirmDiscard: function () {
        return new Promise(function (resolve) {
          const dialog = el("discard-dialog");
          function done() { dialog.removeEventListener("close", done); resolve(dialog.returnValue === "discard"); }
          dialog.returnValue = "cancel"; dialog.addEventListener("close", done); dialog.showModal();
        });
      }
    });
  }
  global.RNShell = Object.freeze({ createHistory: createHistory, readLayout: readLayout, mount: mount });
})(typeof window !== "undefined" ? window : globalThis);
