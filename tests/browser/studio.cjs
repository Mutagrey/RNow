const assert = require("node:assert/strict");
const fs = require("node:fs/promises");
const path = require("node:path");
const { once } = require("node:events");
const { setTimeout: delay } = require("node:timers/promises");
const { createSimulator } = require("../chat/server.cjs");
const Chat = require("../../web/plugins/web-chat/service.js");

module.exports = async function checkStudio({call, evaluate, until, click, base, bindings, byteFixture}) {
  const studio = base + "/web/plugins/studio/index.html";
  await call("Page.navigate",{url:studio});
  await until('document.getElementById("project")?.value === "Мой плагин"');
  assert(await evaluate('document.querySelector(".CodeMirror").getBoundingClientRect().height > 200'));
  const choose = text => evaluate('Array.from(document.querySelectorAll("#panel-body button")).find(b=>b.textContent === '+JSON.stringify(text)+').click()');
  const edit = v => evaluate('document.querySelector(".CodeMirror").CodeMirror.setValue('+JSON.stringify(v)+'); document.querySelector(".CodeMirror").CodeMirror.replaceRange(" ", {line:0,ch:0});');
  await click("create");await evaluate('document.querySelector("#panel-body input").value="Браузерный тест"');await choose("Создать");
  await until('document.getElementById("project").value === "Браузерный тест" && !document.querySelector("dialog").open');
  await click("preview");await until('document.querySelector("#frame-box iframe")?.srcdoc.includes("Мой плагин")');
  const frameSessions = new Map();
  async function frameEval(expression) {
    const targets = (await call("Target.getTargets")).targetInfos;
    const target = targets.find(t => t.type === "iframe" && t.url === "about:srcdoc");
    let params = {expression,returnByValue:true}, session;
    if (target) {
      if (!frameSessions.has(target.targetId)) frameSessions.set(target.targetId,(await call("Target.attachToTarget",{targetId:target.targetId,flatten:true})).sessionId);
      session = frameSessions.get(target.targetId);
    } else {
      const frame = (await call("Page.getFrameTree")).frameTree.childFrames?.[0]?.frame;
      if (!frame) return null;
      const world = await call("Page.createIsolatedWorld",{frameId:frame.id,worldName:"studio-test"});
      params.contextId = world.executionContextId;
    }
    return (await call("Runtime.evaluate",params,session)).result.value;
  }
  async function waitFrame(expr) {
    for(let i=0;i<100;i++){
      try { if(await frameEval(expr))return; } catch(e) { if(!/context|target.*closed|frame.*not found/i.test(e.message))throw e; }
      await delay(40);
    }
    throw Error("Sandbox frame: "+expr+" "+JSON.stringify((await call("Target.getTargets")).targetInfos.map(t=>[t.type,t.url])));
  }
  await waitFrame('document.querySelector("h1")?.textContent === "Мой плагин"');
  assert.equal(await frameEval('(()=>{try{return parent.document.body!=null}catch{return false}})()'),false);
  await click("source");await click("publish");await until('document.getElementById("status").value.includes("1.0.0")');
  await evaluate('Array.from(document.querySelectorAll("#tree button")).find(b=>b.textContent==="plugin.json").click()');
  const m=JSON.parse(await evaluate('document.querySelector(".CodeMirror").CodeMirror.getValue()'));m.version="1.1.0";await edit(JSON.stringify(m,null,2));
  await click("diff");await until('document.querySelector("#changes .add")');await click("publish");await until('document.getElementById("status").value.includes("1.1.0")');
  await click("versions");await choose("Вернуть");await until('document.getElementById("status").value.includes("1.0.0")');
  await call("Page.navigate",{url:studio});await until('document.getElementById("project")?.options.length===2');
  await evaluate('const p=document.getElementById("project");p.value="Браузерный тест";p.dispatchEvent(new Event("change"))');
  await until('document.getElementById("tree")?.innerText.includes("plugin.json")');
  await click("versions");await until('document.getElementById("panel-body").textContent.includes("1.0.0 · активна")');await click("dismiss");
  await click("libraries");assert.equal(await evaluate('document.querySelectorAll("#panel-body a[href^=https]").length'),3);await choose("Подключить");await until('document.querySelector(".CodeMirror").CodeMirror.getValue().includes("5.65.16")');
  await click("save");await until('document.getElementById("save").disabled');
  // Start a second IDB transaction with an obsolete revision.
  assert.equal(await evaluate(`(async()=>{const a=RNowProject.openBrowserStore(),b=RNowProject.openBrowserStore();
    const key="concurrency", value=RNowProject.fresh(key); const v=await a.save(key,value,"missing");
    const replies=await Promise.allSettled([a.save(key,value,v),b.save(key,value,v)]);
    await a.close();await b.close();return replies.filter(r=>r.status==="rejected" && r.reason.code==="CONFLICT").length;})()`),1);
  assert.equal(await evaluate(`(async()=>{
    const root=await navigator.storage.getDirectory(),folder=await root.getDirectoryHandle("folder-ui",{create:true});
    const a=RNowProject.folderStore(folder),b=RNowProject.folderStore(folder),value=RNowProject.fresh("Disk");
    const v=await a.save("",value,"missing"); const right=structuredClone(value);value.draft["app.js"]="left";right.draft["app.js"]="right";
    const out=await Promise.allSettled([a.save("",value,v),b.save("",right,v)]);
    const result=out.filter(r=>r.status==="rejected"&&r.reason.code==="CONFLICT").length;
    await root.removeEntry("folder-ui",{recursive:true});return result;})()`),1);
  await click("copy");await choose("Создать");await until('document.getElementById("project").value==="Моя мастерская"');
  await click("preview");await until('document.querySelector("#frame-box iframe")?.srcdoc.length > 100000');
  await waitFrame('document.querySelector("#project")?.value === "Мой плагин"');
  console.log("PASS browser / Studio edit, sandbox, persistent drafts and rollback, optimistic IndexedDB, vendor catalog, recursive Studio copy");

  const sim=createSimulator();sim.server.listen(0,"127.0.0.1");await once(sim.server,"listening");
  const origin="http://127.0.0.1:"+sim.server.address().port;
  const {targetId}=await call("Target.createTarget",{url:"about:blank"});
  const remote=(await call("Target.attachToTarget",{targetId,flatten:true})).sessionId;
  const site = async expression=>{
    const r=await call("Runtime.evaluate",{expression,returnByValue:true,awaitPromise:true},remote);
    if(r.exceptionDetails)throw Error(r.exceptionDetails.exception?.description||r.exceptionDetails.text);
    return r.result.value;
  };
  const driver=await fs.readFile(path.join(__dirname,"../../web/plugins/web-chat/site-driver.js"),"utf8");
  const tickets=new Map(); let serial=0;
  // Substitute only the Windows control transport. All site actions execute against its real DOM and socket.
  const transport={async request(method,p){
    if(method==="chat.open"){await call("Page.navigate",{url:p.origin},remote);return {chatId:"fixture"};}
    if(method==="chat.close")return {};
    if(method==="chat.action"){
      const ticket=String(++serial);tickets.set(ticket,await site("("+driver+")("+JSON.stringify({...p,origin})+")"));return {ticket};
    }
    const value=tickets.get(p.ticket);tickets.delete(p.ticket);return {pending:false,value};
  }};
  const service=Chat.create(transport,origin,{interval:15});
  try{
    await service.open();
    for(let i=0;i<100 && !await site('!!document.getElementById("login")');i++)await delay(20);
    await assert.rejects(service.action("snapshot"),{code:"LOGIN_REQUIRED"});
    await site('document.getElementById("login").click()');
    for(let i=0;i<100 && !await site('!!document.querySelector("[data-rnow-chat]")');i++)await delay(20);
    const first=await service.action("snapshot");await service.action("model","local-large",first.session);
    let streaming=false;const response=await service.send("реальный WebSocket",first.session,s=>{streaming ||= s.streaming;});
    assert(streaming);assert.equal(response,"Ответ local-large · реальный WebSocket");
    await service.action("new");const second=await service.action("snapshot");assert.notEqual(first.session,second.session);
    const ctl=new AbortController();const pending=service.send("долгий ответ ".repeat(10),second.session,s=>{if(s.streaming)ctl.abort();},ctl.signal);
    await assert.rejects(pending,{name:"AbortError"});await service.stop(second.session);
    await service.select(first.session);await delay(160);const after=await service.action("snapshot");
    assert.equal(after.messages.at(-1).text,response);assert.equal(after.sessions.length,2);
    await assert.rejects(service.action("send","stale",second.session),{code:"STALE_SESSION"});
    assert.equal(await site('typeof window.chrome?.webview'),"undefined");
    // Drive the shipped Studio/chat plugin via its MessagePort with a test-only Office control transport.
    const name="RNowChatTestRequest", contract=require("../../config/bridge.json");
    await call("Runtime.addBinding",{name});
    bindings.set(name,async ev=>{
      const req=JSON.parse(ev.payload);let response;
      try {
        let result;
        if(req.method==="app.info") result={commands:contract.operations,version:"test",protocolVersion:1,pageId:"page",sessionId:"session",capabilities:{chat:true}};
        else if(req.method==="resources.list")result={items:[]};
        else if(req.method.startsWith("files.") || req.method.startsWith("resources.")) result=await byteFixture.command(req.method,req.params);
        else if(req.method==="chat.open")result=await transport.request("chat.open",{origin});
        else result=await transport.request(req.method,req.params);
        response={v:1,id:req.id,ok:true,result};
      } catch(e){response={v:1,id:req.id,ok:false,error:{code:"TEST_SITE",message:e.message}};}
      await evaluate("window.RNowChatTestReply?.("+JSON.stringify(response)+")").catch(()=>{});
    });
    const hook=await fs.readFile(path.join(__dirname,"chat-fixture.js"),"utf8");
    const {identifier}=await call("Page.addScriptToEvaluateOnNewDocument",{source:"if (window === top) {"+hook+"}"});
    await call("Page.navigate",{url:studio});await until('document.getElementById("environment")?.innerText.startsWith("Excel")');
    await click("chat");await waitFrame('!!document.getElementById("connect")');
    await frameEval('document.getElementById("connect").click()');
    await waitFrame('document.getElementById("state")?.textContent.includes("Войдите")');
    await site('document.getElementById("login").click()');
    for(let i=0;i<100 && !await site('!!document.querySelector("[data-rnow-chat]")');i++)await delay(20);
    await frameEval('document.getElementById("refresh").click()');
    await waitFrame('document.getElementById("sessions")?.options.length===1');
    await frameEval('document.getElementById("message").value="из плагина";document.getElementById("send").click()');
    await waitFrame('document.getElementById("history")?.textContent.includes("Ответ local-small · из плагина")');
    // Use the actual agent panel on a copy of Studio, then inspect the edit in its outer workspace.
    await evaluate('const picker=document.getElementById("project");picker.value="Моя мастерская";picker.dispatchEvent(new Event("change"))');
    await until('document.getElementById("project").value==="Моя мастерская"');
    await click("resources");await until('document.getElementById("panel-body").innerText.includes("draft.edit")');
    await evaluate('Array.from(document.querySelectorAll("#panel-body label")).find(e=>e.textContent.includes("draft.edit")).querySelector("input").click()');
    await choose("Задание агенту");await choose("Подключить чат");await until('document.getElementById("dialog-status").textContent.includes("Войдите")');
    await site('document.getElementById("login").click()');
    for(let i=0;i<100 && !await site('!!document.querySelector("[data-rnow-chat]")');i++)await delay(20);
    await evaluate('document.querySelector("#panel-body textarea").value="правка агента"');await choose("Отправить задание");
    await until('document.querySelector("#panel-body pre")?.textContent.endsWith("}}")');await choose("Применить предложенный вызов");
    await until('document.getElementById("tree").textContent.includes("answer.txt")');
    await click("dismiss");await evaluate('Array.from(document.querySelectorAll("#tree button")).find(b=>b.textContent==="answer.txt").click()');
    assert.equal(await evaluate('document.querySelector(".CodeMirror").CodeMirror.getValue()'),"правка агента");
    await call("Page.navigate",{url:base+"/web/diagnostics/stream.html"});await until('typeof document.querySelector("#run")?.onclick === "function"');
    await click("run");await until('/PASS|FAIL/.test(document.querySelector("#result")?.textContent)',45000);
    assert.match(await evaluate('document.getElementById("result").textContent'),/PASS · 32 МиБ/);
    assert.deepEqual(byteFixture.counts,{writes:128,reads:128});
    console.log("PASS browser / 32 MiB diagnostic via 128 binary PUTs and 128 GETs with real Chrome fetch and a test file service");
    await call("Page.removeScriptToEvaluateOnNewDocument",{identifier});bindings.delete(name);
    console.log("PASS browser / shipped chat plugin and agent proposal applied to a Studio copy through its checked tool");
    console.log("PASS browser / isolated chat simulator, manual login boundary, real WebSocket streaming, model, history, cancellation and stale session");
  }finally{await service.dispose();await call("Target.closeTarget",{targetId});sim.close();}
};
