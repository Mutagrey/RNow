(function (root, build) {
  const api = build();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowProject = api;
})(globalThis, function () {
  "use strict";
  const exact = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-(?:0|[1-9]\d*|[0-9A-Za-z-]*[A-Za-z-][0-9A-Za-z-]*)(?:\.(?:0|[1-9]\d*|[0-9A-Za-z-]*[A-Za-z-][0-9A-Za-z-]*))*)?(?:\+[0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*)?$/;
  const own = (o, k) => Object.hasOwn(o, k);
  const record = o => o && typeof o === "object" && !Array.isArray(o);
  function path(name) {
    if (typeof name !== "string" || name.length > 220 || !name.split("/").every(p =>
      /^[\p{L}\p{N}_. -]+$/u.test(p) && !/[. ]$/.test(p) && !["__proto__", "prototype", "constructor"].includes(p)))
      throw Error("Недопустимое имя файла.");
    return name;
  }
  function validateFiles(files) {
    if (!record(files) || !own(files, "plugin.json") || Object.keys(files).length > 160) throw Error("Нужен plugin.json.");
    for (const [name, text] of Object.entries(files)) {
      path(name);
      if (typeof text !== "string" || text.length > 2097152) throw Error("Файл слишком большой.");
    }
  }
  function manifest(files, versions) {
    validateFiles(files);
    const m = JSON.parse(files["plugin.json"]);
    if (!record(m) || m.schemaVersion !== 1 || typeof m.name !== "string" || !m.name.trim() || m.name.length > 120 ||
        typeof m.id !== "string" || (!/^[a-z][a-z0-9]*(?:[.-][a-z0-9]+)*$/.test(m.id) || m.id.length > 64) || !exact.test(m.version) ||
        !own(files, path(m.entry)) || !/\.html?$/i.test(m.entry)) throw Error("Проверьте id, версию и entry в plugin.json.");
    if (!Array.isArray(m.permissions) || new Set(m.permissions).size !== m.permissions.length ||
        m.permissions.some(p => !["files.read","files.write","excel.read","excel.write","draft.read","draft.edit","chat.ui","vba.read","vba.write"].includes(p)))
      throw Error("Неизвестное или повторное право.");
    if (!record(m.dependencies) || (m.config !== undefined && !record(m.config)) ||
        (m.rules !== undefined && (!Array.isArray(m.rules) || !m.rules.every(v => typeof v === "string" && v.length <= 2000))))
      throw Error("Проверьте зависимости, config и rules.");
    for (const [id, version] of Object.entries(m.dependencies)) {
      if (!own(versions, id) || !exact.test(version) || ![versions[id]].flat().includes(version)) throw Error("Недоступна зависимость " + id + "@" + version);
    }
    return m;
  }
  function fresh(name, id = "my.plugin") {
    const m = { schemaVersion: 1, id, name, version: "1.0.0", entry: "index.html", permissions: [], dependencies: {}, config: {}, rules: [] };
    return { formatVersion: 1, draft: { "plugin.json": JSON.stringify(m, null, 2), "index.html": '<!doctype html>\n<html lang="ru">\n<meta charset="utf-8">\n<link rel="stylesheet" href="style.css">\n<main><h1></h1></main>\n<script src="app.js"></script>\n</html>',
      "style.css": "body { margin: 32px; font: 16px system-ui; color: #263b34; }", "app.js": 'document.querySelector("h1").textContent = RNPlugin.config.title || "Мой плагин";' },
      releases: [], active: null };
  }
  function verify(state) {
    if (!record(state) || state.formatVersion !== 1 || !record(state.draft) || !Array.isArray(state.releases) ||
        state.releases.length > 64 || !state.releases.every(r => record(r) && exact.test(r.version) && record(r.files)) ||
        new Set(state.releases.map(r => r.version)).size !== state.releases.length ||
        (state.active !== null && !state.releases.some(r => r.version === state.active))) throw Error("Неизвестный или повреждённый формат проекта.");
    validateFiles(state.draft);
    for (const release of state.releases) {
      validateFiles(release.files);
      if (JSON.parse(release.files["plugin.json"]).version !== release.version) throw Error("Повреждена версия снимка.");
    }
    return state;
  }
  function activate(state, versions) {
    verify(state);
    const m = manifest(state.draft, versions);
    if (state.releases.some(r => r.version === m.version)) throw Error("Версия уже сохранена. Увеличьте version в plugin.json.");
    if (state.releases.length >= 64) throw Error("Проект содержит 64 выпуска. Создайте копию.");
    const next = structuredClone(state);
    next.releases.push({ version: m.version, files: structuredClone(state.draft) });
    next.active = m.version;
    return next;
  }
  function rollback(state, version) {
    verify(state);
    if (!state.releases.some(r => r.version === version)) throw Error("Версия не найдена.");
    return { ...structuredClone(state), active: version };
  }
  function conflict() { return Object.assign(Error("Проект изменён в другом окне. Откройте его заново перед сохранением."), { code: "CONFLICT" }); }
  function openBrowserStore(database = "rnow.studio") {
    const ready = new Promise((resolve, reject) => {
      const req = indexedDB.open(database, 1);
      req.onupgradeneeded = () => req.result.createObjectStore("projects", { keyPath: "key" });
      req.onsuccess = () => resolve(req.result); req.onerror = () => reject(req.error);
    });
    async function transaction(mode, job) {
      const db = await ready;
      return new Promise((resolve, reject) => {
        const tx = db.transaction("projects", mode);
        const store = tx.objectStore("projects");
        let result, failure;
        const controls = { done: v => { result = v; }, fail: e => { failure = e; tx.abort(); } };
        tx.oncomplete = () => resolve(result);
        tx.onabort = () => reject(failure || tx.error || conflict()); tx.onerror = () => {};
        job(store, controls);
      });
    }
    return {
      list: () => transaction("readonly", (s, c) => { const r = s.getAllKeys(); r.onsuccess = () => c.done(r.result); }),
      load: key => transaction("readonly", (s, c) => { const r = s.get(key); r.onsuccess = () => c.done(r.result); }),
      save: (key, value, expected) => transaction("readwrite", (s, c) => {
        const r = s.get(key);
        r.onsuccess = () => {
          if ((r.result?.revision ?? "missing") !== expected) return c.fail(conflict());
          const revision = crypto.randomUUID();
          s.put({ key, value, revision }); c.done(revision);
        };
      }),
      async close() { (await ready).close(); }
    };
  }
  const fileName = "rnow.project.json";
  function nativeStore(resources, binding) {
    const target = { binding, path: fileName };
    return {
      async load() {
        try {
          const { bytes, revision } = await resources.read(target);
          return { value: verify(JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes))), revision };
        } catch (e) { if (e.code === "NOT_FOUND") return; throw e; }
      },
      async save(_key, value, revision) {
        const bytes = new TextEncoder().encode(JSON.stringify(value));
        return (await resources.write(target, bytes, revision)).revision;
      }
    };
  }
  function folderStore(dir) {
    const fingerprint = async file => Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256", await file.arrayBuffer())), b => b.toString(16).padStart(2,"0")).join("");
    async function load() {
      let f;
      try { f = await (await dir.getFileHandle(fileName)).getFile(); }
      catch (e) { if (e.name === "NotFoundError") return; throw e; }
      if (!f.size) throw Error("Файл проекта пуст.");
      return { value: verify(JSON.parse(await f.text())), revision: await fingerprint(f) };
    }
    return { load, async save(_key, value, expected) {
      // The Web Lock serializes cooperating RNow tabs on this origin.
      return navigator.locks.request("rnow-folder-project", async () => {
        if (((await load())?.revision ?? "missing") !== expected) throw conflict();
        const bytes = new Blob([JSON.stringify(value)]);
        const handle = await dir.getFileHandle(fileName, { create: true });
        let writer;
        try { writer = await handle.createWritable(); await writer.write(bytes); await writer.close(); }
        catch (e) {
          if (writer) await writer.abort().catch(() => {});
          if (expected === "missing") {
            try {
              const current = await dir.getFileHandle(fileName);
              if (await current.isSameEntry(handle) && (await current.getFile()).size === 0) await dir.removeEntry(fileName);
            } catch { /* Preserve the original write error. */ }
          }
          throw e;
        }
        return fingerprint(bytes);
      });
    } };
  }
  function orderedLibraries(dependencies,catalog) {
    const ordered=[],resolved=new Map(),visiting=new Set();
    function visit(id,version) {
      if(visiting.has(id))throw Error("Цикл библиотек: "+id);
      if(resolved.has(id)){
        if(resolved.get(id)!==version)throw Error("Конфликт версий библиотеки "+id);
        return;
      }
      const pkg=catalog.packages.find(p=>p.id===id && p.version===version);
      if(!pkg)throw Error("Нет локальной версии "+id+"@"+version);
      visiting.add(id);
      for(const [name,pin] of Object.entries(pkg.dependencies||{}))visit(name,pin);
      visiting.delete(id);resolved.set(id,version);ordered.push(pkg);
    }
    for(const [id,version] of Object.entries(dependencies))visit(id,version);
    return ordered;
  }
  function publishLibrary(id,version,source,dependencies,catalog) {
    if(!/^[a-z][a-z0-9]*(?:[.-][a-z0-9]+)*$/.test(id) || id.length>64 || !exact.test(version) ||
      !source.trim() || source.length>2097152)throw Error("Проверьте ID, точную версию и файл JS.");
    if(Object.hasOwn(Object.prototype,id) || id==="prototype" || id.startsWith("rnow.") ||
      catalog.packages.some(p=>p.id===id && (!p.local || p.version===version)))throw Error("Имя или версия библиотеки заняты.");
    const pkg={id,version,kind:"library",local:true,dependencies:{...dependencies},files:[{path:"module.js",source}]};
    orderedLibraries({[id]:version},{packages:[...catalog.packages,pkg]});return pkg;
  }
  return { manifest, path, fresh, verify, activate, rollback, openBrowserStore, nativeStore, folderStore, fileName,orderedLibraries,publishLibrary };
});
