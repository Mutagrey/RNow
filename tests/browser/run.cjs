// End-to-end checks in an installed Chromium browser. Node 22+, no npm dependencies.
const assert = require("node:assert/strict");
const { spawn } = require("node:child_process");
const { once } = require("node:events");
const fs = require("node:fs/promises");
const http = require("node:http");
const os = require("node:os");
const path = require("node:path");
const { setTimeout: delay } = require("node:timers/promises");
const ROOT = path.resolve(__dirname, "../..");

async function main() {
  const profile = await fs.mkdtemp(path.join(os.tmpdir(), "rnow-chrome-"));
  const byteFixture = require("./byte-fixture.cjs").createBytes(profile);
  const mime = { ".html": "text/html", ".css": "text/css", ".js": "text/javascript" };
  const server = http.createServer(async (req, res) => {
    if (await byteFixture.route(req,res)) return;
    const name = new URL(req.url, "http://localhost").pathname;
    if (!/^\/(web|prototypes)\/[\w./-]+$/.test(name)) { res.writeHead(404).end(); return; }
    try {
      const body = await fs.readFile(path.join(ROOT, name));
      res.writeHead(200, { "Content-Type": (mime[path.extname(name)] || "text/plain") + "; charset=utf-8" }).end(body);
    } catch { res.writeHead(404).end(); }
  });
  const browser = spawn(process.env.CHROME_BIN || "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome", [
    "--headless", "--disable-background-networking", "--disable-extensions", "--no-first-run", "--no-default-browser-check",
    "--remote-debugging-pipe", "--window-size=1400,960", "--user-data-dir=" + profile, "about:blank"
  ], { stdio: ["ignore", "ignore", "ignore", "pipe", "pipe"] });
  let session, sequence = 0, buffer = "", stopped = null;
  const waiting = new Map(), exceptions = [], bindings = new Map();
  const exited = new Promise(resolve => browser.once("close", resolve));
  function stop(error) {
    stopped = error;
    for (const item of waiting.values()) item.reject(error);
    waiting.clear();
  }
  browser.on("error", stop);
  browser.stdio[3].on("error", stop);
  browser.on("exit", code => stop(new Error("Chrome exited: " + code)));
  browser.stdio[4].setEncoding("utf8").on("data", chunk => {
    buffer += chunk;
    let end;
    while ((end = buffer.indexOf("\0")) >= 0) {
      const message = JSON.parse(buffer.slice(0, end));
      buffer = buffer.slice(end + 1);
      if (message.method === "Runtime.exceptionThrown") exceptions.push(message.params.exceptionDetails);
      if (message.method === "Runtime.bindingCalled") bindings.get(message.params.name)?.(message.params);
      const task = waiting.get(message.id);
      if (!task) continue;
      waiting.delete(message.id);
      if (message.error) task.reject(new Error(message.error.message));
      else task.resolve(message.result);
    }
  });
  async function call(method, params = {}, sessionId = session) {
    if (stopped) throw stopped;
    const id = ++sequence;
    let timer;
    try {
      return await new Promise((resolve, reject) => {
        timer = setTimeout(() => reject(new Error("Chrome timeout: " + method)), 12000);
        const origin = new Error(method + " " + String(params.expression || "").slice(0, 100));
        waiting.set(id, { resolve, reject: e => { origin.message += " — " + e.message; reject(origin); } });
        browser.stdio[3].write(JSON.stringify({ id, method, params, sessionId }) + "\0");
      });
    } finally { clearTimeout(timer); waiting.delete(id); }
  }
  async function evaluate(expression) {
    const reply = await call("Runtime.evaluate", { expression, returnByValue: true, awaitPromise: true });
    if (reply.exceptionDetails) throw new Error(reply.exceptionDetails.exception?.description || reply.exceptionDetails.text);
    return reply.result.value;
  }
  async function until(expression, timeout = 6000) {
    const deadline = Date.now() + timeout;
    while (Date.now() < deadline) {
      try { if (await evaluate(expression)) return; }
      catch (e) { if (!/context.*(?:destroyed|specified id)|execution context/i.test(e.message)) throw e; }
      await delay(40);
    }
    const detail = await evaluate('({url: location.pathname, status: document.querySelector("#status")?.textContent, error: document.querySelector("#message")?.textContent, result:document.querySelector("#result")?.textContent, progress:document.querySelector("progress")?.value})');
    throw new Error("UI timeout: " + expression + " " + JSON.stringify({ detail, exceptions }));
  }
  const sel = id => 'document.getElementById(' + JSON.stringify(id) + ')';
  const click = id => evaluate(sel(id) + ".click()");
  const input = (selector, value) => evaluate('(() => { const el = document.querySelector(' + JSON.stringify(selector) +
    '); el.value = ' + JSON.stringify(value) + '; el.dispatchEvent(new Event("input", {bubbles:true})); })()');
  try {
    server.listen(0, "127.0.0.1");
    await once(server, "listening");
    const base = "http://127.0.0.1:" + server.address().port;
    const { targetId } = await call("Target.createTarget", { url: "about:blank" });
    session = (await call("Target.attachToTarget", { targetId, flatten: true })).sessionId;
    await call("Page.enable");
    await call("Runtime.enable");
    const version = (await call("Browser.getVersion")).product;
    if(process.argv[2]==="workspace"){
      await require("./workspace.cjs")({call,evaluate,until,click,base,bindings,byteFixture});
      assert.deepEqual(exceptions,[]);return;
    }
    const workbench = base + "/web/plugins/workbench/index.html";
    await call("Page.navigate", { url: workbench });
    await until(sel("last-error-code") + '?.textContent === "NO_HOST"');
    assert(await evaluate(sel("read") + ".disabled"));
    assert(await evaluate('getComputedStyle(document.getElementById("workbench")).display === "flex"'));
    assert(await evaluate('document.getElementById("nav-data").getBoundingClientRect().width > 0'));
    console.log("PASS " + version + " / workbench layout and disconnected startup");

    const mock = await fs.readFile(path.join(__dirname, "fake-bridge.js"), "utf8");
    const { version: product } = require("../../config/product.json");
    const contract = require("../../config/bridge.json");
    const { identifier } = await call("Page.addScriptToEvaluateOnNewDocument", {
      source: mock + "\nRNowTestFixture.contract = " + JSON.stringify(contract) +
        "; RNowTestFixture.productVersion = " + JSON.stringify(product) + ";"
    });
    await call("Page.navigate", { url: workbench });
    await until(sel("status") + '?.textContent === "Excel подключён"');
    assert.equal(await evaluate(sel("version") + ".textContent"), product);
    await input("#address", "A1"); await click("read");
    await until('document.querySelector("#grid textarea")?.value === "исходное"');
    await input("#grid textarea", "новое"); await click("write");
    await until('RNowTestFixture.cell === "новое" && document.getElementById("write").disabled');
    assert.equal(await evaluate("RNowTestFixture.writes"), 1);
    await input("#grid textarea", "черновик");
    await evaluate('RNowTestFixture.change("другая правка")');
    await click("write"); await until(sel("last-error-code") + '.textContent === "CONFLICT"');
    assert.equal(await evaluate('document.querySelector("#grid textarea").value'), "черновик");
    assert.equal(await evaluate("RNowTestFixture.cell"), "другая правка");
    await click("read"); await until(sel("discard-dialog") + ".open");
    await click("discard-cancel"); await until("!" + sel("read") + ".disabled");
    assert.equal(await evaluate('document.querySelector("#grid textarea").value'), "черновик");
    await click("read"); await until(sel("discard-dialog") + ".open"); await click("discard-accept");
    await until('document.querySelector("#grid textarea").value === "другая правка"');
    await click("nav-application");
    assert(await evaluate(sel("view-application") + ".getBoundingClientRect().height > 0"));
    await click("theme");
    assert.equal(await evaluate("document.documentElement.dataset.theme"), "dark");
    console.log("PASS browser + test bridge / read, conditional write, conflict, draft, navigation, theme");

    await call("Page.removeScriptToEvaluateOnNewDocument", { identifier });
    const preview = base + "/prototypes/workspace/index.html";
    await call("Page.navigate", { url: preview });
    await until('document.querySelector("#code-editor")');
    assert(await evaluate('document.querySelector(".notice").innerText.includes("Демонстрационные данные")'));
    await input("#code-editor", "Проверка сохранения"); await click("save-file");
    await call("Page.navigate", { url: preview });
    await until('document.querySelector("#code-editor")?.value === "Проверка сохранения"');
    await click("command-open"); await until(sel("palette") + ".open");
    await require("./studio.cjs")({call, evaluate, until, click, base, bindings, byteFixture});
    await require("./workspace.cjs")({call,evaluate,until,click,base,bindings,byteFixture});
    assert.deepEqual(exceptions, []);
    console.log("PASS browser / prototype edit, reload, command palette");
  } finally {
    browser.kill();
    await exited;
    server.close();
    await byteFixture.close();
    await fs.rm(profile, { recursive: true, force: true, maxRetries: 4, retryDelay: 100 });
  }
}
main().catch(error => { console.error(error.stack || error.message); process.exitCode = 1; });
