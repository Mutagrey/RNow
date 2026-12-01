(() => {
  "use strict";
  const $ = id => document.getElementById(id), P = RNowProject;
  const embedded = window.RNowEmbedded;
  const appRoot = embedded ? new URL("https://bundle.invalid/") : new URL("../../", document.baseURI);
  const text = async path => {
    if (embedded && Object.hasOwn(embedded, path)) return embedded[path];
    const r = await fetch(new URL(path, appRoot)); if (!r.ok) throw Error("Не удалось открыть " + path);
    return r.text();
  };
  const json = async path => JSON.parse(await text(path));
  const uid = () => crypto.randomUUID();
  function memoryStore() {
    const map = new Map();
    return { list: async () => [...map.keys()], load: async k => structuredClone(map.get(k)), close() {},
      async save(k,value,expected) {
        if ((map.get(k)?.revision ?? "missing") !== expected) throw Error("Конфликт черновика.");
        const revision = uid(); map.set(k, { value: structuredClone(value), revision }); return revision;
      } };
  }
  const shelf = embedded ? memoryStore() : P.openBrowserStore();
  const libraryStore = embedded ? memoryStore() : P.openBrowserStore("rnow.libraries.v1");
  const backends = new Map(), bindings = new Map(), selectedTools = new Set(["draft.read"]);
  const chatKey = "Веб-чат · мастерская";
  const railButtons = new Map([[chatKey, $("chat")]]);
  const lifetime = new AbortController();
  const client = !embedded && window.chrome?.webview ? RNBridge.createClient(chrome.webview, { timeoutMs: 60000 }) : null;
  let host, resources, vendor, builtins, catalog, current, state, revision, file, saved, tabs, mode = "source";
  const libraries={packages:[]},versions=Object.create(null);
  let dirty = false, locked = false, frameClose, launch = 0, navigation = 0, resourceId = "", workspace;
  const editor = CodeMirror.fromTextArea($("code"), { lineNumbers: true, indentUnit: 2, tabSize: 2, lineWrapping: true });
  editor.getInputField().setAttribute("aria-label", "Код файла");
  const body = $("panel-body"), panel = $("panel");
  function report(message = "", error = false) {
    $("status").textContent = message; $("status").dataset.error = String(error);
    if (panel.open) { $("dialog-status").textContent = message; }
  }
  const run = fn => async (...args) => { try { await fn(...args); } catch (e) { report(e.message || String(e),true); } };
  const button = (label, fn) => { const b = document.createElement("button"); b.textContent = label; b.onclick = run(fn); return b; };
  const element = (tag, value) => { const node = document.createElement(tag); node.textContent = value || ""; return node; };
  function input(label, value = "", tag = "input") {
    const box = element("label", label), field = element(tag); field.value = value; box.append(field); body.append(box); return field;
  }
  function dialog(title) {
    $("panel-title").textContent = title; body.replaceChildren(); $("dialog-status").textContent = "";
    if (!panel.open) panel.showModal();
  }
  $("dismiss").onclick = () => panel.close();
  const ok = (label, fn) => body.append(button(label, fn));
  function promptText(title, label, value, confirm, callback) {
    dialog(title); const field = input(label, value);
    ok(confirm, async () => { const v = field.value.trim(); if (!v) throw Error("Введите название."); await callback(v); panel.close(); });
    field.focus(); field.select();
  }
  function mark(on) {
    dirty = on; $("dirty").textContent = on ? "Есть несохранённые изменения" : "";
    $("save").disabled = !on || locked;
  }
  function closeFrame() {
    launch++;
    if (frameClose) { frameClose(); frameClose = null; }
    if (document.body.classList.contains("plugin-mode")) {
      document.body.classList.remove("plugin-mode");
      selectNavigation($("studio-view"));
      $("shell-title").textContent = describeProject();
    }
  }
  function showMode(next) {
    mode = next;
    for (const id of ["source","diff","preview"]) $(id).setAttribute("aria-pressed", String(id === next));
    $("editor").hidden = next !== "source"; $("changes").hidden = next !== "diff"; $("frame-box").hidden = next !== "preview";
    if (next === "source") editor.refresh();
  }
  function selectFile(name) {
    closeFrame(); file = name; if (!tabs.includes(name)) tabs.push(name);
    showMode("source");
    editor.setOption("mode", name.endsWith(".html") ? "htmlmixed" : name.endsWith(".css") ? "css" : "javascript");
    editor.setValue(state.draft[name]); editor.clearHistory(); $("filename").textContent = name; tree();
  }
  function tree() {
    $("tree").replaceChildren(); $("tabs").replaceChildren();
    const filter = $("search").value.toLowerCase(), groups = new Map([["",$("tree")]]);
    for (const path of Object.keys(state.draft).sort()) {
      if (!path.toLowerCase().includes(filter)) continue;
      const parts = path.split("/"); let prefix = "", parent = $("tree");
      for (const part of parts.slice(0,-1)) {
        prefix += "/" + part;
        if (!groups.has(prefix)) {
          const group = element("details"); group.open = !!filter || file.startsWith(prefix.slice(1) + "/");
          const summary=element("summary",part);summary.prepend(RNowFileIcons.draw({kind:"folder"}));group.append(summary);parent.append(group);groups.set(prefix, group);
        }
        parent = groups.get(prefix);
      }
      const b = button(parts.at(-1), () => selectFile(path));b.prepend(RNowFileIcons.draw({path}));b.title=RNowFileIcons.label({path})+" · "+path;b.setAttribute("aria-current", String(file === path)); parent.append(b);
    }
    for (const path of tabs) {
      const b = button(path.split("/").at(-1), () => selectFile(path)); b.setAttribute("role","tab");b.prepend(RNowFileIcons.draw({path}));b.title=RNowFileIcons.label({path})+" · "+path;
      b.setAttribute("aria-selected", String(path === file)); $("tabs").append(b);
    }
  }
  editor.on("change", (_cm, change) => {
    if (!state || change.origin === "setValue") return;
    state.draft[file] = editor.getValue(); mark(true);
  });
  $("search").oninput = tree;
  function describeProject() { try { return JSON.parse(state.draft["plugin.json"]).name || current; } catch { return current; } }
  function selectNavigation(selected) {
    for (const b of $("ws-rail").querySelectorAll("[aria-pressed]")) b.setAttribute("aria-pressed", String(b === selected));
  }
  function activeRelease(project) {
    if (!project?.active || !Array.isArray(project.releases)) return;
    return project.releases.find(r => r?.version === project.active);
  }
  function updateLauncher(key, project) {
    const release = activeRelease(project);
    let name;
    if (release) {
      try { name = JSON.parse(release.files["plugin.json"]).name; } catch { /* The editor can report an invalid project. */ }
    }
    let b = railButtons.get(key);
    if (typeof name !== "string" || !name.trim()) {
      if (key === chatKey) name = "Веб-чат";
      else { b?.remove(); railButtons.delete(key); return; }
    }
    if (!b) {
      b = button("", () => openPlugin(key));
      b.className = "plugin-initials";
      b.setAttribute("aria-pressed", "false");
      railButtons.set(key, b); $("plugin-rail").append(b);
    }
    if (key !== chatKey) {
      const words = name.trim().split(/\s+/u);
      b.textContent = (words.length > 1 ? [...words[0]][0] + [...words[1]][0] : [...words[0]].slice(0,2).join("")).toLocaleUpperCase("ru");
    }
    b.setAttribute("aria-label", name);
    b.title = [name, release?.version, key !== chatKey && key !== name ? key : ""].filter(Boolean).join(" · ");
  }
  async function restoreLaunchers() {
    for (const key of await shelf.list()) {
      const rec = await shelf.load(key);
      updateLauncher(key, rec?.value);
    }
  }
  async function choices() {
    const keys = [...new Set([...(await shelf.list()), ...backends.keys()])];
    $("project").replaceChildren(...keys.map(k => new Option(k, k, false, k === current)));
  }
  async function load(key, turn = ++navigation, keepTools = false) {
    const db = backends.get(key) || shelf, rec = await db.load(key);
    if (turn !== navigation) return false;
    if (!rec) throw Error("Проект отсутствует.");
    const next = P.verify(rec.value);
    closeFrame();
    if (!(keepTools && key === current && revision === rec.revision)) {
      selectedTools.clear(); selectedTools.add("draft.read"); resourceId = "";
    }
    state = next; current = key; revision = rec.revision; saved = structuredClone(state.draft);
    updateLauncher(key, state);
    let entry; try { entry = JSON.parse(state.draft["plugin.json"]).entry; } catch { /* Editable invalid draft. */ }
    tabs = []; selectFile(Object.hasOwn(state.draft,entry) ? entry : "plugin.json"); mark(false); await choices();
    if (turn !== navigation) return false;
    report();
    if(!document.body.classList.contains("workspace-mode"))$("shell-title").textContent=describeProject();
    return true;
  }
  function guard(fn) {
    if (locked) return;
    if (!dirty) return fn();
    dialog("Оставить несохранённые изменения?");
    ok("Сохранить и продолжить", async () => { await persist(state); panel.close(); await fn(); });
    ok("Продолжить без сохранения", async () => { panel.close(); await fn(); });
  }
  async function persist(candidate) {
    if (locked) throw Error("Сохранение уже выполняется.");
    const db = backends.get(current) || shelf;
    const surfaces = [$("ws-rail"),$("plugin-studio"),panel];
    locked = true; surfaces.forEach(node => { node.inert = true; }); $("save").disabled = true; editor.setOption("readOnly",true);
    const frozen = structuredClone(candidate), key = current;
    try {
      const next = await db.save(key, frozen, revision);
      state = frozen; revision = next; saved = structuredClone(state.draft); mark(false); updateLauncher(key, state);
    } finally { locked = false; surfaces.forEach(node => { node.inert = false; }); editor.setOption("readOnly",false); mark(dirty); }
  }
  async function newProject(key, data = P.fresh(key, "plugin." + uid()), turn = ++navigation) {
    if (await shelf.load(key) || backends.has(key)) throw Object.assign(Error("Такое имя уже есть."),{code:"CONFLICT"});
    await shelf.save(key, data, "missing"); return load(key, turn);
  }
  $("project").onchange = run(async e => { const k = e.target.value; $("project").value = current; await guard(() => load(k)); });
  $("plugin-menu").addEventListener("beforetoggle", e => {
    if (e.newState === "open") $("plugin-menu").style.setProperty("--menu-top", $("plugin-add").getBoundingClientRect().top + "px");
  });
  $("create").onclick = run(() => {
    $("plugin-menu").hidePopover();
    return guard(() => promptText("Новый проект", "Название", "", "Создать", async k => {
      if (await newProject(k)) switchView(false);
    }));
  });
  $("add").onclick = () => promptText("Добавить файл", "Путь в проекте", "", "Добавить", name => {
    P.path(name); if (Object.hasOwn(state.draft,name)) throw Error("Файл уже существует.");
    state.draft[name] = ""; selectFile(name); mark(true);
  });
  $("save").onclick = run(async () => { await persist(state); report("Черновик сохранён"); });
  $("source").onclick = () => { closeFrame(); showMode("source"); };
  $("diff").onclick = () => {
    closeFrame(); showMode("diff");
    const active = state.releases.find(r => r.version === state.active);
    RNowTextDiff.render($("changes"),RNowTextDiff.format((active?.files || saved)[file] || "",state.draft[file]));
  };
  function restrictTarget(a, id) {
    if (!id || resourceId !== id || a.binding !== id) throw Error("Выберите ресурс и разрешите его в инструментах.");
    return bindings.get(resourceId);
  }
  const decode = bytes => new TextDecoder("utf-8",{fatal:true}).decode(bytes);
  function baseProviders() {
    const boundId = resourceId;
    const providers = {
      "draft.read": ({path}) => { P.path(path); if (!Object.hasOwn(state.draft,path)) throw Error("Файл не найден."); return state.draft[path]; },
      "draft.edit": ({path,text}) => {
        P.path(path); if (locked) throw Error("Идёт сохранение.");
        state.draft[path] = text;
        if (path === file) editor.setValue(text);
        mark(true); tree(); return { draft: true, path };
      }
    };
    if (!resources) return providers;
    if (resourceId) {
      providers["resources.list"] = async (a) => {
        if (!a.binding) return { items:resourceId === boundId ? [bindings.get(boundId)] : [] }; restrictTarget(a,boundId); return resources.list(a);
      };
      providers["resources.describe"] = a => { restrictTarget(a,boundId); return resources.describe(a.binding); };
      providers["resources.read"] = async (a,s) => { restrictTarget(a,boundId); return a.kind === "range" ? resources.read(a,{signal:s}) : resources.readText(a,{signal:s,maxBytes:100000}); };
      providers["resources.write"] = (a,s) => { restrictTarget(a,boundId); const {values,text,expectedRevision,...target} = a;
        if (target.kind === "file" && typeof text !== "string") throw Error("Ожидается текст.");
        return resources.write(target, target.kind === "range" ? values : new TextEncoder().encode(text), expectedRevision,{signal:s}); };
      providers["image.describe"] = async (a,s) => { restrictTarget(a,boundId); return RNowFormats.imageInfo((await resources.read(a,{signal:s})).bytes); };
      for (const [tool, pkg, parse] of [["xlsx.sheets","sheetjs",bytes => XLSX.read(bytes,{type:"array",bookSheets:true}).SheetNames],
        ["pdf.pages","pdf-lib",async bytes => (await PDFLib.PDFDocument.load(bytes)).getPageCount()]]) {
        providers[tool] = async (a,s) => { restrictTarget(a,boundId); await loadLibrary(pkg); const r = await resources.read(a,{signal:s}); return parse(r.bytes); };
      }
    }
    return providers;
  }
  const libraryLoads = new Map();
  function loadLibrary(id) {
    if (!libraryLoads.has(id)) {
      const entry = vendor.packages.find(p => p.id === id).files[0];
      libraryLoads.set(id, new Promise((resolve,reject) => {
        const script = document.createElement("script"); script.src = new URL(entry.path,appRoot);
        script.onload = resolve; script.onerror = () => { libraryLoads.delete(id); reject(Error("Не удалось открыть " + id)); };
        document.head.append(script);
      }));
    }
    return libraryLoads.get(id);
  }
  function availableTools(manifest, lifetime) {
    const providers = baseProviders();
    const bound = bindings.get(resourceId), permissions = new Set(manifest.permissions);
    const allowed = [...selectedTools].filter(name => {
      if (name.startsWith("draft.")) return permissions.has(name);
      if (!bound || (name === "resources.write" && !bound.write)) return false;
      const domain = bound.kind === "workbook" ? "excel" : "files";
      if (["xlsx.sheets","pdf.pages","image.describe"].includes(name) && domain !== "files") return false;
      return permissions.has(domain + (name === "resources.write" ? ".write" : ".read"));
    });
    const definitions = [...catalog.tools];
    // Saved v1 projects declare an origin and use the original fixed-markup protocol.
    if(client && host?.capabilities.chat && permissions.has("chat.ui") && manifest.config?.origin){
      const legacy=RNowChat.create(client,manifest.config.origin,{legacy:true});
      lifetime.addEventListener("abort",()=>legacy.dispose().catch(()=>{}),{once:true});
      for(const action of ["open","snapshot","new","select","model","send","stop"]){
        const name="chat."+action;
        definitions.push({name,description:action,inputSchema:{type:"object",properties:{value:{type:"string",maxLength:8000},session:{type:"string",maxLength:96}}}});
        allowed.push(name);providers[name]=async a=>{if(action==="open"){await legacy.open();return true;}return legacy.action(action,a.value,a.session,lifetime);};
      }
    }
    return RNowTools.create({tools:definitions}, allowed, providers, lifetime);
  }
  async function confirmReview(name) {
    dialog("Доступ изменённого плагина");
    body.append(element("p","«"+name+"» получит доступ к локальной истории и выбранным проектам."));
    return new Promise(resolve=>{
      let accepted=false;
      panel.addEventListener("close",()=>resolve(accepted),{once:true});
      ok("Открыть с этими правами",()=>{accepted=true;panel.close();});
    });
  }
  async function display(files, incoming, launcher) {
    closeFrame();
    const mine = launch, m = P.manifest(files,versions), life = new AbortController();
    const self = m.id === "rnow.studio" && Object.hasOwn(files,"plugins/studio/studio.js");
    frameClose = () => life.abort();
    let reviewTools;
    try {
      if (m.id === "rnow.web-chat" && (files["review.js"] || m.dependencies["rnow.review"])) {
        if (embedded) throw Error("Откройте веб-чат в основной Мастерской для доступа к локальной истории.");
        const stock = await chatFiles();
        if (mine !== launch) return;
        const modified = Object.keys(files).length !== Object.keys(stock).length || Object.keys(stock).some(k => files[k] !== stock[k]);
        if (modified && !await confirmReview(m.name)) { if (mine === launch) closeFrame(); return; }
        if (mine !== launch) return;
        reviewTools = await RNowReviewHost.create({client,resources,host,shelf,backends,vendor,libraries,versions,catalog,text,signal:life.signal,manifest:m,changed:choices,guide:files["authoring.md"],incoming,
          async returnReply(reply){
            if(await workspace.receive(reply))setTimeout(()=>{if(mine===launch){closeFrame();switchView(true);}},0);
            return true;
          }});
      }
      const page = await RNowFrame.build(files,m,libraries,text,self ? files : {});
      if (mine !== launch) {life.abort();return;}
      const frame = element("iframe"); frame.title = m.name;
      $("frame-box").replaceChildren(frame); showMode("preview");
      const packages = RNPackages.createRegistry();
      for (const [id,version] of Object.entries(m.dependencies)) {
        packages.register({id,version,kind:"library"}, () => ({exports:{id,version}}));
      }
      packages.register({id:m.id,version:m.version,kind:"plugin",dependencies:m.dependencies}, env => {
        const dispose = RNowFrame.mount(frame,page,reviewTools || availableTools(m,env.signal));
        return {exports:{name:m.name},dispose};
      });
      const scope = packages.createScope();
      frameClose = () => { life.abort(); scope.dispose().catch(e => report(e.message,true)); frame.remove(); };
      await scope.resolve({id:m.id,version:m.version});
      if (launcher && mine === launch) {
        document.body.classList.add("plugin-mode");
        $("shell-title").textContent = m.name; selectNavigation(launcher);
      }
    } catch(e) {
      life.abort();
      if(mine===launch && frameClose)closeFrame();
      throw e;
    }
  }
  $("preview").onclick = run(() => display(state.draft));
  $("publish").onclick = run(async () => {
    const projectKey = current, prior = revision, original = JSON.stringify(state.draft);
    const next = P.activate(state,versions);
    // Assemble before publishing so an unresolved script cannot become active.
    const m = P.manifest(next.draft,versions); await RNowFrame.build(next.draft,m,libraries,text);
    if (current !== projectKey || revision !== prior || original !== JSON.stringify(state.draft)) throw Error("Черновик изменился. Проверьте его снова.");
    await persist(next); report("Активна версия " + state.active);
  });
  $("versions").onclick = () => {
    dialog("Версии проекта");
    if (!state.releases.length) body.append(element("p","У проекта ещё нет активированной версии."));
    for (const r of [...state.releases].reverse()) {
      const row = element("div"); row.className = "row"; row.append(element("span",r.version + (state.active === r.version ? " · активна" : "")));
      row.append(button("Открыть",async () => { panel.close(); await display(r.files); }));
      if (state.active !== r.version) row.append(button("Вернуть",async () => {
        await persist(P.rollback(state,r.version)); panel.close(); report("Активна версия " + r.version);
      }));
      body.append(row);
    }
  };
  async function refreshLibraries(){
    const local=await Promise.all((await libraryStore.list()).map(async k=>(await libraryStore.load(k)).value));
    libraries.packages=[...vendor.packages,...builtins.packages,...local];
    for(const pkg of libraries.packages){
      const pins=libraries.packages.filter(p=>p.id===pkg.id).map(p=>p.version);
      versions[pkg.id]=pins.length===1?pins[0]:pins;
    }
  }
  $("libraries").onclick = run(async () => {
    await refreshLibraries();
    dialog("Локальные библиотеки");
    for (const pkg of libraries.packages) {
      const row = element("div"); row.className = "row"; row.append(element("span",pkg.id + " " + pkg.version));
      const script = pkg.files.find(f => pkg.id === "codemirror" ? f.path.endsWith("/codemirror.min.js") : f.path.endsWith(".js"));
      let url;
      if(script?.url){
        const a=element("a","Скачать JS");a.href=script.url;a.target="_blank";a.rel="noopener noreferrer";row.append(a);
        url=element("input");url.readOnly=true;url.value=script.url;url.setAttribute("aria-label","Ссылка для скачивания "+pkg.id);
      }
      row.append(button("Подключить",() => {
        const m = JSON.parse(state.draft["plugin.json"]); m.dependencies[pkg.id] = pkg.version;
        state.draft["plugin.json"] = JSON.stringify(m,null,2); selectFile("plugin.json"); mark(true); panel.close();
      }));
      body.append(row);if(url)body.append(url);
    }
    body.append(element("h3","Опубликовать свой JS"));
    const source=input("Файл проекта","","select");
    for(const name of Object.keys(state.draft).filter(k=>/\.js$/i.test(k)))source.add(new Option(name,name,false,name===file));
    const id=input("ID библиотеки"),version=input("Версия библиотеки","1.0.0");
    ok("Опубликовать библиотеку",async()=>{
      const manifest=P.manifest(state.draft,versions);
      const pkg=P.publishLibrary(id.value.trim(),version.value.trim(),state.draft[source.value]||"",manifest.dependencies,libraries);
      await libraryStore.save(pkg.id+"@"+pkg.version,pkg,"missing");await refreshLibraries();
      panel.close();report("Библиотека доступна плагинам · "+pkg.id+"@"+pkg.version);
    });
  });
  async function chatFiles() {
    const files={};
    for (const name of ["plugin.json","index.html","panel.css","panel.js","authoring.md"])
      files[name]=await text("plugins/web-chat/"+name);
    return files;
  }
  function switchView(home) {
    document.body.classList.toggle("workspace-mode",home);
    selectNavigation(home ? $("home-view") : $("studio-view"));
    $("shell-title").textContent=home?$("ws-area-name").textContent:(state?describeProject():"Редактор плагинов");
    if(home)workspace?.refresh().catch(e=>report(e.message,true));else {workspace?.suspend();editor.refresh();}
  }
  function openPlugin(key, incoming) {
    const launcher = railButtons.get(key);
    if (!incoming && launcher?.getAttribute("aria-pressed") === "true") { navigation++; return; }
    return guard(async () => {
      const turn = ++navigation;
      if (key === chatKey && !await shelf.load(key)) {
        const data = P.fresh(key); data.draft = await chatFiles();
        if (turn !== navigation) return;
        try { await shelf.save(key, data, "missing"); }
        catch (e) { if (e.code !== "CONFLICT") throw e; }
      }
      if (!await load(key, turn, true)) return;
      const files = activeRelease(state)?.files || (key === chatKey ? await chatFiles() : null);
      if (turn !== navigation) return;
      if (!files) throw Error("У плагина нет активной версии.");
      switchView(false);
      await display(files, incoming, launcher);
    });
  }
  const openChat = incoming => openPlugin(chatKey, incoming);
  $("chat").onclick = run(()=>openChat());
  $("studio-view").onclick = run(async () => {
    const turn = ++navigation;
    if (!state) await startEditor(turn);
    else if (!dirty) await load(current, turn, true);
    if (turn !== navigation) return;
    closeFrame(); switchView(false); showMode("source");
  });
  async function selfFiles(get = text) {
    const bundle = JSON.parse(await get("app.json"));
    const needed = bundle.assets.filter(path => /^(core\/|packages\/|ui\/|vendor\/|plugins\/(studio|web-chat)\/|app\.json$)/.test(path));
    const pairs = await Promise.all(needed.map(async k => [k,await get(k)]));
    const files = Object.fromEntries(pairs);
    files["plugin.json"] = files["plugins/studio/plugin.json"];
    return files;
  }
  $("copy").onclick = run(() => guard(() => promptText("Копия мастерской","Название проекта","Моя мастерская","Создать", async name => {
    const data = P.fresh(name); data.draft = await selfFiles(); await newProject(name,data);
  })));
  async function importFolder(root) {
    let list, get;
    if (resources) {
      list = async path => (await resources.list({binding:root.id,path})).items;
      get = async path => decode((await resources.read({binding:root.id,path})).bytes);
    } else {
      const child = async path => { let d = root; for (const part of path.split("/").filter(Boolean)) d = await d.getDirectoryHandle(part); return d; };
      list = async path => { const rows = []; for await (const [name,item] of (await child(path)).entries()) rows.push({name,kind:item.kind === "directory" ? "folder" : "file"}); return rows; };
      get = async path => { const parts = path.split("/"), leaf = parts.pop(); const d = await child(parts.join("/")); return (await (await d.getFileHandle(leaf)).getFile()).text(); };
    }
    const data = P.fresh(root.name), files = await list("");
    if (files.some(r => r.name === "plugin.json")) {
      const sources = {}, walk = async (dir,depth) => {
        if (depth > 12) throw Error("Слишком глубокое дерево.");
        for (const entry of await list(dir)) {
          if (entry.name.startsWith(".") || entry.name === "node_modules") continue;
          const path = (dir && dir + "/") + entry.name;
          if (entry.kind === "folder") await walk(path,depth+1);
          else if (/\.(html?|js|css|json|md|txt)$/i.test(path) && path !== P.fileName) {
            if (Object.keys(sources).length >= 160) throw Error("Лимит проекта — 160 файлов.");
            sources[P.path(path)] = await get(path);
          }
        }
      };
      await walk("",0); P.manifest(sources,versions); data.draft = sources;
    } else if (files.some(f => f.name === "web") && (await list("web")).some(f => f.name === "app.json")) {
      data.draft = await selfFiles(path => get("web/" + path));
    }
    return data;
  }
  async function attachFolder() {
    const turn = ++navigation;
    if (!resources && (!window.showDirectoryPicker || embedded)) throw Error("Выбор папки доступен в Chrome на localhost и в Excel.");
    const root = resources ? await resources.attach("folder","write") : await showDirectoryPicker({mode:"readwrite"});
    let keepBinding = resources && bindings.has(root.id);
    try {
      let key;
      for (const [candidate, db] of backends) {
        const same = resources ? root.identity && root.identity === db.root.identity : await root.isSameEntry(db.root);
        if (same) { key = candidate; break; }
      }
      if (turn !== navigation) return;
      const existing = backends.get(key);
      if (!existing || (resources && !bindings.has(existing.root.id))) {
        key ??= root.name + " · " + uid().slice(0,6);
        const db = resources ? P.nativeStore(resources,root.id) : P.folderStore(root);
        if (!await db.load(key)) {
          const data = await importFolder(root);
          if (turn !== navigation) return;
          await db.save(key,data,"missing");
        }
        if (turn !== navigation) return;
        db.root = root; backends.set(key,db);
        if (resources) { bindings.set(root.id,root); keepBinding = true; }
      }
      if (await load(key, turn)) { switchView(false); report("Папка · " + root.name); }
    } finally {
      if (resources && !keepBinding) { await resources.detach(root.id); bindings.delete(root.id); }
    }
  }
  $("folder").onclick = run(() => { $("plugin-menu").hidePopover(); return guard(attachFolder); });
  async function resourcesDialog() {
    dialog("Ресурсы и инструменты");
    if (resources) {
      for (const item of (await resources.list()).items) bindings.set(item.id,item);
      const row = element("div"); row.className="row";
      const access = element("select"); access.setAttribute("aria-label","Доступ"); access.append(new Option("Чтение","read"), new Option("Чтение и запись","write")); row.append(access);
      for (const [kind,title] of [["workbook","Книга"],["folder","Папка"],["file","Файл"]]) row.append(button("+ " + title, async () => {
        const item = await resources.attach(kind,access.value); bindings.set(item.id,item); resourceId = item.id; await resourcesDialog();
      }));
      body.append(row);
      const choose = element("select"); choose.setAttribute("aria-label","Закреплённый ресурс"); choose.append(new Option("Выберите ресурс",""));
      for (const b of bindings.values()) choose.append(new Option(b.name + " · " + b.kind,b.id,false,b.id === resourceId));
      choose.onchange = run(async () => { resourceId = choose.value; closeFrame(); showMode("source"); await resourcesDialog(); }); body.append(choose);
      const b = bindings.get(resourceId);
      if (b) {
        resourceEditor(b);
        ok("Отключить ресурс",async () => { closeFrame(); showMode("source"); await resources.detach(b.id); bindings.delete(b.id); resourceId = ""; await resourcesDialog(); });
      }
    }
    body.append(element("h3","Инструменты плагина"));
    for (const tool of catalog.tools) {
      const label = element("label"); label.style.display = "block";
      const box = element("input"); box.type = "checkbox"; box.checked = selectedTools.has(tool.name);
      box.onchange = () => { if (box.checked) selectedTools.add(tool.name); else selectedTools.delete(tool.name); closeFrame(); showMode("source"); };
      label.append(box,document.createTextNode(" " + tool.name + " · " + tool.description)); body.append(label);
    }
  }
  function resourceEditor(b) {
    const range = b.kind === "workbook";
    const sheet = range && input("Лист",host.activeSheet || "Лист1");
    const loc = b.kind !== "file" && input(range ? "Диапазон" : "Путь внутри папки",range ? "A1" : "");
    if (b.kind === "folder") ok("Список файлов",async () => {
      const r = await resources.list({binding:b.id,path:loc.value}); report(r.items.map(i => i.name).join(", ") || "Папка пуста");
    });
    if (b.kind === "folder" && b.write) ok("Создать папку",async () => { await resources.mkdir(b.id,loc.value); report("Папка создана"); });
    const area = input(range ? "Значения в JSON" : "Текст UTF-8","","textarea");
    const target = () => range ? {binding:b.id,kind:"range",sheet:sheet.value,address:loc.value} : {binding:b.id,path:loc?.value || ""};
    let last;
    ok("Прочитать",async () => {
      const t = target(); last = undefined; const r = range ? await resources.read(t) : await resources.readText(t);
      area.value = range ? JSON.stringify(r.values) : r.text; last = {key:JSON.stringify(t),revision:r.revision}; report("Прочитано");
    });
    if (!range) ok("Посмотреть файл",async () => {
      const {bytes} = await resources.read(target()), type = RNowFormats.imageType(bytes);
      if (type) {
        const img = element("img"), info = await RNowFormats.imageInfo(bytes);
        const url = URL.createObjectURL(new Blob([bytes],{type}));
        img.alt = b.name; img.style.maxWidth = "100%";
        img.onload = img.onerror = () => URL.revokeObjectURL(url); img.src = url; body.append(img);
        report(info.width + " × " + info.height + " · " + type);
      } else if (String.fromCharCode(...bytes.subarray(0,5)) === "%PDF-") {
        await loadLibrary("pdf-lib"); report("Страниц в PDF · " + (await PDFLib.PDFDocument.load(bytes)).getPageCount());
      } else if (/\.xlsx?$/i.test(loc?.value || b.name)) {
        await loadLibrary("sheetjs"); report("Листы · " + XLSX.read(bytes,{type:"array",bookSheets:true}).SheetNames.join(", "));
      } else { area.value = decode(bytes); report(bytes.length + " байт"); }
    });
    if (b.write) ok("Записать",async () => {
      const t = target(), key = JSON.stringify(t);
      if (range && last?.key !== key) throw Error("Сначала прочитайте выбранный диапазон.");
      const expected = last?.key === key ? last.revision : "missing";
      last = undefined;
      const r = await resources.write(t,range ? JSON.parse(area.value) : new TextEncoder().encode(area.value),expected);
      last = range ? undefined : {key,revision:r.revision}; report(range ? "Записано. Перечитайте диапазон перед следующей записью." : "Сохранено");
    });
  }
  $("resources").onclick = run(resourcesDialog);
  async function start() {
    if (!AbortSignal.any || !window.structuredClone) throw Error("Для мастерской нужен WebView2 или Chrome с AbortSignal.any и structuredClone.");
    const product = await json("core/product.json");
    [vendor,catalog] = await Promise.all([json("vendor/catalog.json"),json("core/tools.json")]);
    builtins=await json("core/libraries.json");await refreshLibraries();
    if (client) { host = await client.request("app.info",{}); resources = RNowResources.create(client); }
    $("environment").textContent = host ? "Excel · " + host.version : embedded ? "Копия · память предпросмотра" : "Браузер · RNow " + product.version;
    if (host) $("environment").title = host.configPath;
    if (embedded) {
      document.body.classList.add("embedded-mode"); switchView(false); await startEditor();
    } else {
      const app=await json("app.json");
      workspace=await RNowWorkspaceUI({client,resources,host,shelf,backends,vendor,versions,libraries,catalog,text,
        signal:lifetime.signal,permissions:[...app.permissions,"draft.read","draft.edit"],changed:choices,guide:await text("plugins/web-chat/authoring.md"),
        loadLibrary,report,dialog,body,el:element,openChat,enter(){
          navigation++;
          if(!document.body.classList.contains("workspace-mode")){closeFrame();switchView(true);}
        }});
      $("workspace").hidden=false;switchView(true);
    }
    $("ws-rail").inert = false;
    await restoreLaunchers();
  }
  async function startEditor(turn = ++navigation) {
    const keys = await shelf.list();
    if (turn !== navigation) return;
    if (keys.length) await load(keys[0], turn); else {
      try { await newProject("Мой плагин", undefined, turn); }
      catch (e) { if (e.code !== "CONFLICT") throw e; await load("Мой плагин", turn); }
    }
  }
  window.addEventListener("beforeunload",e=>{if(dirty||workspace?.hasDirty()){e.preventDefault();e.returnValue="";}});
  window.addEventListener("pagehide", () => { lifetime.abort();closeFrame();resources?.dispose();client?.dispose();shelf.close();libraryStore.close(); }, {once:true});
  run(start)();
})();
