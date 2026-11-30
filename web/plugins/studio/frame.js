"use strict";
window.RNowFrame = (() => {
  function inline(value) { return JSON.stringify(value).replaceAll("<", "\\u003c"); }
  const sandboxPolicy = "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; frame-src about:; form-action 'none'; base-uri 'none'; object-src 'none'";
  function insertScript(doc, text) {
    const el = doc.createElement("script");
    el.textContent = text.replace(/<\/script/gi, "<\\/script");
    return el;
  }
  function local(base, path) {
    const url = new URL(path, "https://bundle.invalid/" + base);
    if (url.origin !== "https://bundle.invalid" || url.search || url.hash) throw Error("Требуется локальный файл: " + path);
    return decodeURIComponent(url.pathname.slice(1));
  }
  async function build(files, manifest, catalog, getAsset, embedded = {}) {
    // A template never enters the Studio DOM. The new document installs CSP before its content.
    const doc = new DOMParser().parseFromString(files[manifest.entry], "text/html");
    for (const node of doc.querySelectorAll("base,meta[http-equiv]")) node.remove();
    const deferred = [];
    for (const node of doc.querySelectorAll("script[src],link[rel=stylesheet]")) {
      const name = local(manifest.entry, node.getAttribute("src") || node.getAttribute("href"));
      if (!Object.hasOwn(files, name)) throw Error("В проекте нет " + name);
      if (node.tagName === "SCRIPT") {
        const script = insertScript(doc,files[name]);
        if (node.defer) { deferred.push(script); node.remove(); } else node.replaceWith(script);
      }
      else { const el = doc.createElement("style"); el.textContent = files[name]; node.replaceWith(el); }
    }
    const prefix = doc.createDocumentFragment();
    const meta = doc.createElement("meta"); meta.httpEquiv = "Content-Security-Policy"; meta.content = sandboxPolicy;
    prefix.append(meta);
    const nonce = crypto.randomUUID();
    prefix.append(insertScript(doc, `(() => {
      let port, serial = 0;
      const waiting = new Map();
      const ready = new Promise(resolve => addEventListener("message", function connected(e) {
        if (e.source !== parent || e.data !== ${inline(nonce)} || !e.ports[0]) return;
        removeEventListener("message", connected); port=e.ports[0];
        port.onmessage = e => { const p=waiting.get(e.data.id); if(!p) return; waiting.delete(e.data.id); e.data.error?p.reject(Object.assign(Error(e.data.error),{code:e.data.code})):p.resolve(e.data.result); };
        resolve();
      }));
      window.RNPlugin = Object.freeze({ config: ${inline(manifest.config || {})}, rules: ${inline(manifest.rules || [])},
        describe: () => call("describe",{}), call });
      async function call(name,args) { await ready; if(waiting.size>=8) throw Error("BUSY");
        const id=++serial; return new Promise((resolve,reject)=>{ waiting.set(id,{resolve,reject}); port.postMessage({id,name,args}); }); }
      window.RNowEmbedded = ${inline(embedded)};
    })();`));
    for (const [id, version] of Object.entries(manifest.dependencies)) {
      const pkg = catalog.packages.find(p => p.id === id && p.version === version);
      if (!pkg) throw Error("Нет локальной версии " + id);
      const assets = pkg.files.filter(f => id !== "codemirror" || /\/codemirror\.min\.(js|css)$/.test(f.path));
      for (const f of assets) {
        const source = await getAsset(f.path);
        if (f.path.endsWith(".css")) { const style = doc.createElement("style"); style.textContent = source; prefix.append(style); }
        else prefix.append(insertScript(doc, source));
      }
    }
    doc.head.prepend(prefix);
    doc.body.append(...deferred);
    // Preserve external defer semantics after inlining by placing deferred scripts after body markup.
    // parseFromString produces inert nodes; scripts execute once when assigned to srcdoc.
    return { html: "<!doctype html>\n" + doc.documentElement.outerHTML, nonce };
  }
  function mount(frame, page, tools) {
    const session = new AbortController(), channel = new MessageChannel();
    let pending = 0;
    channel.port1.onmessage = async e => {
      const { id, name, args } = e.data || {};
      if (!Number.isSafeInteger(id) || session.signal.aborted) return;
      if (pending >= 8) { channel.port1.postMessage({ id, error: "BUSY" }); return; }
      pending++;
      try {
        const result = name === "describe" ? tools.describe() : await tools.call(name, args, session.signal);
        if (!session.signal.aborted) channel.port1.postMessage({ id, result });
      } catch (err) { if (!session.signal.aborted) channel.port1.postMessage({ id, error: String(err.message).slice(0, 500), code:err.code }); }
      finally { pending--; }
    };
    frame.setAttribute("sandbox", "allow-scripts");
    frame.onload = () => { frame.onload = null; frame.contentWindow.postMessage(page.nonce, "*", [channel.port2]); };
    frame.srcdoc = page.html;
    return () => { session.abort(); channel.port1.close(); channel.port2.close(); frame.onload = null; frame.removeAttribute("srcdoc"); };
  }
  return { build, mount };
})();
