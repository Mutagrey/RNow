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
  await until('!document.getElementById("workspace")?.hidden && !!document.getElementById("ws-area-name")?.textContent');await click("studio-view");
  await until('document.getElementById("project")?.value === "Мой плагин"');
  assert(await evaluate('document.querySelector(".CodeMirror").getBoundingClientRect().height > 200'));
  const choose = text => evaluate('Array.from(document.querySelectorAll("#panel-body button")).find(b=>b.textContent === '+JSON.stringify(text)+').click()');
  const edit = v => evaluate('document.querySelector(".CodeMirror").CodeMirror.setValue('+JSON.stringify(v)+'); document.querySelector(".CodeMirror").CodeMirror.replaceRange(" ", {line:0,ch:0});');
  const launcher = 'document.querySelector(\'#plugin-rail button[aria-label="Сводка отчёта"]\')';
  await click("plugin-add");assert(await evaluate('document.querySelector("#plugin-menu").matches(":popover-open")'));
  await click("create");await evaluate('document.querySelector("#panel-body input").value="Сводка отчёта"');await choose("Создать");
  await until('document.getElementById("project").value === "Сводка отчёта" && !document.querySelector("dialog").open');
  assert.equal(await evaluate(launcher), null);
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
      try { if(await frameEval(expr))return; } catch(e) { if(!/context|target.*closed|frame.*not found|no frame for given id found|no target with given id/i.test(e.message))throw e; }
      await delay(40);
    }
    throw Error("Sandbox frame: "+expr+" "+await frameEval('JSON.stringify({status:document.querySelector("#status")?.textContent,dialog:document.querySelector("#dialog-title")?.textContent,error:document.querySelector("#dialog-error")?.textContent})'));
  }
  await waitFrame('document.querySelector("h1")?.textContent === "Мой плагин"');
  assert.equal(await frameEval('(()=>{try{return parent.document.body!=null}catch{return false}})()'),false);
  await click("source");await click("publish");await until('document.getElementById("status").value.includes("1.0.0")');
  await evaluate('Array.from(document.querySelectorAll("#tree button")).find(b=>b.textContent==="plugin.json").click()');
  const m=JSON.parse(await evaluate('document.querySelector(".CodeMirror").CodeMirror.getValue()'));m.version="1.1.0";m.config.title="Выпуск 1.1";await edit(JSON.stringify(m,null,2));
  await click("diff");await until('document.querySelector("#changes .add")');await click("publish");await until('document.getElementById("status").value.includes("1.1.0")');
  await until(launcher+'?.title.includes("1.1.0")');
  await click("versions");await choose("Вернуть");await until(launcher+'?.title.includes("1.0.0")');
  const folderLauncher = 'document.querySelector(\'#plugin-rail button[aria-label="Справочник"]\')';
  await evaluate(`(async()=>{
    const dir=await (await navigator.storage.getDirectory()).getDirectoryHandle("tools",{create:true});
    const draft=RNowProject.fresh("Справочник");await RNowProject.folderStore(dir).save("",RNowProject.activate(draft,{}),"missing");
    window.showDirectoryPicker=async()=>dir;
  })()`);
  await click("plugin-add");await click("folder");await until(folderLauncher+'?.title.includes("1.0.0")');
  await evaluate(folderLauncher+'.click()');await until('document.body.classList.contains("plugin-mode") && document.querySelector("#shell-title").textContent==="Справочник"');
  const firstFolderKey = await evaluate('document.getElementById("project").value');
  await click("plugin-add");await click("folder");
  await until('!document.body.classList.contains("plugin-mode") && document.getElementById("status").value==="Папка · tools"');
  assert.equal(await evaluate('document.getElementById("project").value'), firstFolderKey, "Reopening the same folder should select its existing project");
  const folderButtons = 'document.querySelectorAll(\'#plugin-rail button[aria-label="Справочник"]\').length';
  assert.equal(await evaluate(folderButtons), 1);
  await evaluate(`(async()=>{
    const other=await (await navigator.storage.getDirectory()).getDirectoryHandle("another",{create:true});
    const dir=await other.getDirectoryHandle("tools",{create:true});
    await RNowProject.folderStore(dir).save("",RNowProject.activate(RNowProject.fresh("Справочник"),{}),"missing");
    window.showDirectoryPicker=async()=>dir;
  })()`);
  await click("plugin-add");await click("folder");await until(folderButtons+'===2 && document.getElementById("project").value!=='+JSON.stringify(firstFolderKey));
  assert.notEqual(await evaluate('document.getElementById("project").value'), firstFolderKey, "Different folders with the same name are separate projects");
  await call("Page.navigate",{url:studio});await until('!!document.getElementById("ws-area-name")?.textContent && '+launcher+'?.title.includes("1.0.0")');
  assert.equal(await evaluate(folderLauncher),null);
  const railLayout = `(()=>{const rect=id=>document.getElementById(id).getBoundingClientRect(),rail=rect("ws-rail");
    return rail.width===44 && rail.right<=rect("ws-sidebar").left && rect("chat").right<=rail.right &&
      rect("plugin-add").top>=rect("plugin-rail").bottom && !document.querySelector(".workspace-topbar button,.workspace-topbar select");})()`;
  assert(await evaluate(railLayout));
  await call("Emulation.setDeviceMetricsOverride",{width:540,height:720,deviceScaleFactor:1,mobile:false});
  try { assert(await evaluate(railLayout)); } finally { await call("Emulation.clearDeviceMetricsOverride"); }
  await evaluate('(async()=>{'+launcher+'.click();document.getElementById("ws-nav-search").click();const db=RNowProject.openBrowserStore();await db.list();await db.close();})()');
  assert(await evaluate('document.body.classList.contains("workspace-mode") && document.querySelector("#ws-nav-search[aria-pressed=true]")!==null'));
  await evaluate(launcher+'.click()');await until('document.body.classList.contains("plugin-mode")');
  await waitFrame('document.querySelector("h1")?.textContent==="Мой плагин"');
  assert(await evaluate(launcher+'.getAttribute("aria-pressed")==="true" && document.querySelectorAll("#ws-rail [aria-pressed=true]").length===1 && document.querySelector(".workspace-topbar").getBoundingClientRect().height===0 && document.querySelector("#frame-box iframe").getBoundingClientRect().top===0'));
  await click("studio-view");await until('document.getElementById("project")?.value==="Сводка отчёта" && !document.querySelector("#frame-box iframe")');
  await edit("черновик");await evaluate(launcher+'.click()');await until('document.querySelector("#panel[open]")?.textContent.includes("без сохранения")');
  await click("dismiss");assert.equal(await evaluate('document.querySelector("#editor .CodeMirror").CodeMirror.getValue()')," черновик");
  await evaluate(launcher+'.click()');await choose("Продолжить без сохранения");await until('document.body.classList.contains("plugin-mode")');
  await click("studio-view");await until('document.getElementById("project")?.options.length===2 && !document.querySelector("#frame-box iframe")');
  console.log("PASS browser / desktop and narrow plugin rail, persisted active release after rollback, stale selection, dirty draft and return to editor");
  await until('document.getElementById("tree")?.innerText.includes("plugin.json")');
  await click("versions");await until('document.getElementById("panel-body").textContent.includes("1.0.0 · активна")');await click("dismiss");
  await click("libraries");await until('document.getElementById("panel-title").textContent==="Локальные библиотеки"');assert.equal(await evaluate('document.querySelectorAll("#panel-body a[href^=https]").length'),4);await choose("Подключить");await until('document.querySelector(".CodeMirror").CodeMirror.getValue().includes("5.65.16")');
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

  // Ordinary Chrome uses its own IndexedDB. An earlier, edited v1 Studio project is kept intact.
  await evaluate(`(async()=>{const db=RNowProject.openBrowserStore(),value=RNowProject.fresh("Старый чат");value.draft["notes.txt"]="мои изменения";await db.save("Веб-чат",value,"missing");await db.close();})()`);
  await click("chat");await waitFrame('document.querySelector("#feed button")?.textContent==="Подключить проект"');
  await frameEval('document.querySelector("#project-add").click()');await waitFrame('!!document.querySelector("#dialog[open] select")');
  await frameEval(`(()=>{const f=document.querySelector("#dialog-body select");f.value="manual";f.onchange();document.querySelectorAll("#dialog-body input")[1].value="Локальный проект";
    [...document.querySelectorAll("#dialog-body button")].find(b=>b.textContent==="Подключить").click();})()`);
  await waitFrame('document.querySelector("#dialog-title").textContent==="Новый чат" && !document.body.hasAttribute("aria-busy")');
  await frameEval('document.querySelector("#dialog-body input").value="Локальный чат";document.querySelector("#dialog-body button").click()');
  await waitFrame('document.querySelector("#title").textContent==="Локальный чат" && !document.body.hasAttribute("aria-busy")');
  await frameEval('document.querySelector("#message").value="черновик на Mac";document.querySelector("#message").dispatchEvent(new Event("input"))');
  await until(`(async()=>{const db=RNowProject.openBrowserStore("rnow.review.v1");const keys=await db.list();let ok=false;for(const k of keys)if(k.endsWith(".chat.json"))ok=(await db.load(k)).value.draft.text==="черновик на Mac";await db.close();return ok;})()`);
  await click("studio-view");await until('!document.body.classList.contains("plugin-mode") && !document.querySelector("#frame-box iframe")');
  await click("chat");await waitFrame('document.querySelector("#message").value==="черновик на Mac"');
  assert(await frameEval('document.querySelector("#message").getBoundingClientRect().width>240 && document.querySelector("main").scrollWidth<=document.querySelector("main").clientWidth'));
  assert.equal(await evaluate(`(async()=>{const db=RNowProject.openBrowserStore();const r=await db.load("Веб-чат");await db.close();return r.value.draft["notes.txt"];})()`),"мои изменения");
  console.log("PASS browser / offline local chat, real IndexedDB draft after reopening, preserved edited v1 project");
  const sim=createSimulator(),other=createSimulator();
  for(const fixture of [sim,other]){fixture.server.listen(0,"127.0.0.1");await once(fixture.server,"listening");}
  const origin="http://127.0.0.1:"+sim.server.address().port;
  const alt="http://127.0.0.1:"+other.server.address().port+"/rooms/planning?thread=42";
  const {targetId}=await call("Target.createTarget",{url:"about:blank"});
  const remote=(await call("Target.attachToTarget",{targetId,flatten:true})).sessionId;
  const site=async expression=>{const r=await call("Runtime.evaluate",{expression,returnByValue:true,awaitPromise:true},remote);
    if(r.exceptionDetails)throw Error(r.exceptionDetails.exception?.description||r.exceptionDetails.text);return r.result.value;};
  const driver=await fs.readFile(path.join(__dirname,"../../web/plugins/web-chat/site-driver.js"),"utf8");
  const tickets=new Map();let serial=0,siteOrigin,opens=0;
  const transport={async request(method,p){
    if(method==="chat.open"){assert([origin,new URL(alt).origin].includes(new URL(p.url).origin));siteOrigin=new URL(p.url).origin;opens++;await call("Page.navigate",{url:p.url},remote);return {chatId:"fixture"};}
    if(method==="chat.close")return {};
    if(method==="chat.action"){
      const ticket=String(++serial);tickets.set(ticket,await site("("+driver+")("+JSON.stringify({...p,origin:siteOrigin})+")"));return {ticket};
    }
    const value=tickets.get(p.ticket);tickets.delete(p.ticket);return {pending:false,value};
  }};
  const service=Chat.create(transport,origin,{interval:12});
  const waitSite=async expr=>{for(let i=0;i<150;i++){if(await site(expr))return;await delay(20);}throw Error("Remote page: "+expr);};
  try{
    await service.open();await waitSite('!!document.getElementById("login")');
    const firstProfile={composer:"[data-chat-composer]",send:"[data-chat-send]",user:'[data-chat-message="user"]',assistant:'[data-chat-message="assistant"]',
      model:"[data-chat-model]",new:"[data-chat-new]",stop:"[data-chat-stop]",busy:"[data-chat-stop]",select:"[data-chat-session]",thread:'[aria-current="true"]'};
    await service.action("profile",JSON.stringify(firstProfile));
    assert.equal((await service.action("state")).ready,false);await site('document.getElementById("login").click()');await waitSite('!!document.querySelector("[data-rnow-chat]")');
    const first=await service.action("state");await service.action("model","local-large",first.session);
    await service.submit("реальный WebSocket",first.session);await waitSite('document.querySelector("main").dataset.streaming==="false"');
    assert.equal((await service.capture(first.session)).raw,"Ответ local-large · реальный WebSocket");
    await service.action("new");const second=await service.action("state");assert.notEqual(first.session,second.session);
    await service.submit("долгий ответ ".repeat(10),second.session);await service.action("stop","",second.session);
    await service.action("select",first.sessions[0]);await assert.rejects(service.submit("stale",second.session),{code:"STALE_SESSION"});
    assert.equal(await site('typeof window.chrome?.webview'),"undefined");await service.dispose();
    console.log("PASS browser / external WebSocket site, manual login, model, stop and stale conversation");

    const altService=Chat.create(transport,alt,{interval:10});await altService.open();
    const selectors={composer:"#compose",send:"#submit",assistant:"article.from-model",user:".outbound",busy:"#working",thread:"#conversation",upload:"#attachment",edit:"#revise"};
    await waitSite('!!document.querySelector("#compose")');await altService.action("profile",JSON.stringify(selectors));
    const conversation=(await altService.action("state")).session;
    const long="🙂\nСтрока с пробелами  \n".repeat(7600);
    await site('window.uploadEvents=0;document.querySelector("#attachment").onchange=()=>window.uploadEvents++');
    await altService.upload([{filename:"образец.pdf",mime:"application/pdf",base64:Buffer.from("%PDF-1.7\n").toString("base64")},
      {filename:"имя.txt",mime:"text/plain",base64:Buffer.from("файл🙂").toString("base64")}],conversation);
    assert.equal(await site("window.uploadEvents"),1);
    const sent=await altService.submit(long,conversation);await waitSite('document.querySelector("#working").hidden');
    assert.equal((await altService.capture(conversation)).raw,"  Ответ\n"+long+"\n  ");
    assert.deepEqual(await site("window.sends[0].files"),["образец.pdf","имя.txt"]);assert.equal(await site("window.sends.length"),1);
    await site('document.querySelector("article:last-child").innerHTML=\'<pre><code class="language-rnow-review">{"schemaVersion":1,"actions":[],"questions":[]}</code></pre>\'');
    const rich=await altService.capture(conversation,true);assert.match(rich.formatted,/```rnow-review/);assert.doesNotMatch(rich.raw,/```/);
    const beforeEdit=await site('document.querySelectorAll(".outbound").length');
    await assert.rejects(altService.submit("не тот запрос",conversation,"stale-run"),{code:"STALE_SESSION"});
    await altService.submit("Исправленное сообщение",conversation,sent.run);await waitSite('document.querySelector("#working").hidden');
    assert.equal(await site('document.querySelectorAll(".outbound").length'),beforeEdit);
    assert.equal((await altService.capture(conversation)).raw,"  Ответ\nИсправленное сообщение\n  ");
    await altService.dispose();
    console.log("PASS browser / second origin, contenteditable, Unicode file upload, chunked prompt and complete raw/rendered code");

    const name="RNowChatTestRequest",contract=require("../../config/bridge.json");
    const modules={First:"Public Sub One()\n  one = 1\nEnd Sub",Second:"Public Sub Two()\n  two = 2\nEnd Sub",Third:"' third = 3\n"+"\u03B1 ".repeat(6500)};
    const revisions=Object.fromEntries(Object.keys(modules).map(k=>[k,"r0"])),writes=[];
    await call("Runtime.addBinding",{name});
    bindings.set(name,async ev=>{
      const req=JSON.parse(ev.payload);let response;
      try{
        const p=req.params;let result;
        if(req.method==="app.info")result={commands:contract.operations,version:"test",protocolVersion:1,pageId:"page",sessionId:"session",capabilities:{chat:true,vbaRead:true,vbaWrite:true}};
        else if(req.method==="resources.attach" && p.kind==="workbook")result={id:"bound-book",kind:"workbook",name:"Книга.xlsm",identity:"saved-test-book",write:true};
        else if(req.method==="vba.modules")result={items:Object.keys(modules).map(name=>({name,type:1}))};
        else if(req.method==="vba.read"){assert.equal(p.binding,"bound-book");result={text:modules[p.module].slice(p.offset,p.offset+100000),size:modules[p.module].length,revision:revisions[p.module]};}
        else if(req.method==="vba.checkWrite"){assert.equal(revisions[p.module],p.expectedRevision);result={};}
        else if(req.method==="vba.write"){assert.equal(p.binding,"bound-book");assert.equal(revisions[p.module],p.expectedRevision);
          writes.push(p.module);modules[p.module]=modules[p.module].slice(0,p.start)+p.text+modules[p.module].slice(p.start+p.count);result={revision:revisions[p.module]="r"+writes.length};}
        else if(req.method==="resources.list")result={items:[]};
        else if(req.method==="chat.storage"||req.method.startsWith("files.")||req.method.startsWith("resources."))result=await byteFixture.command(req.method,p);
        else result=await transport.request(req.method,p);
        response={v:1,id:req.id,ok:true,result};
      }catch(e){response={v:1,id:req.id,ok:false,error:{code:e.code||"TEST_SITE",message:e.message}};}
      await evaluate("window.RNowChatTestReply?.("+JSON.stringify(response)+")").catch(()=>{});
    });
    const hook=await fs.readFile(path.join(__dirname,"chat-fixture.js"),"utf8");
    const {identifier}=await call("Page.addScriptToEvaluateOnNewDocument",{source:"if (window === top) {"+hook+"}"});
    const fc=async id=>{await waitFrame('!document.body.hasAttribute("aria-busy")');return frameEval('document.getElementById('+JSON.stringify(id)+').click()');};
    const fb=async(label,scope="#dialog-body")=>{
      const expression='[...document.querySelectorAll('+JSON.stringify(scope+" button")+')].find(b=>b.textContent==='+JSON.stringify(label)+')';
      await waitFrame('!!('+expression+') && !document.body.hasAttribute("aria-busy")');await frameEval(expression+'.click()');
    };
    const field=async(label,value)=>{
      const expression='[...document.querySelectorAll("#dialog-body .field")].find(l=>l.firstChild.textContent==='+JSON.stringify(label)+').querySelector("input,textarea,select")';
      await waitFrame('!!('+expression+')');await frameEval('(()=>{const f='+expression+';f.value='+JSON.stringify(value)+';f.dispatchEvent(new Event("change",{bubbles:true}));})()');
    };
    const dlgTitle=label=>waitFrame('document.querySelector("#dialog[open] #dialog-title")?.textContent==='+JSON.stringify(label));
    const closed=()=>waitFrame('!document.querySelector("#dialog[open]")');
    await call("Page.navigate",{url:studio});await until('document.getElementById("environment")?.innerText.startsWith("Excel")');
    await click("chat");await waitFrame('document.querySelector("#feed button")?.textContent==="Подключить проект"');
    await fc("project-add");await dlgTitle("Подключить проект");await field("Источник","workbook");await fb("Подключить");
    await dlgTitle("Новый чат");await field("Название","Разбор книги");await fb("Создать чат");await closed();
    await fc("context");await dlgTitle("Добавить контекст");await fb("Добавить");await closed();
    assert.equal(await frameEval('document.querySelectorAll("#chips button").length'),3);
    await fc("site-settings");await dlgTitle("Внешний сайт");await field("Полный URL",alt);await fb("Открыть сайт");
    await waitFrame('document.querySelector("#dialog-error").textContent.includes("Войдите")');
    await waitSite('!!document.querySelector("#compose")');
    for(const role of ["composer","send","assistant","user","thread"]){
      await field("Элемент сайта",role);await fb("Указать на сайте");await waitFrame('document.querySelector("#dialog-error").textContent.includes("Щёлкните")');
      await site('document.querySelector('+JSON.stringify(selectors[role])+').click()');await fb("Получить выбор");
      await waitFrame('document.querySelector("#dialog-error").textContent.includes("сохранено")');
    }
    await fb("Привязать открытый диалог");await closed();
    const actions=["First","Second","Third"].map((name,i)=>({id:"a"+(i+1),label:name,kind:"replace",target:"T"+(i+1),anchor:["one = 1","two = 2","third = 3"][i],text:"updated = "+(i+1)}));
    const raw="  Пояснение  \n"+"Данные ".repeat(1100)+"\n```rnow-review\n"+JSON.stringify({schemaVersion:1,actions,questions:[{id:"q",kind:"text",label:"Что проверить?"}]})+"\n```\n ";
    await site("window.nextReply="+JSON.stringify(raw));
    await frameEval('document.querySelector("#message").value="Предложите три правки"');await fc("preview");await dlgTitle("Проверить отправку");
    assert((await frameEval('document.querySelector("#dialog-body pre").textContent')).includes(modules.Third.slice(-11000)));
    await fb("Отправить один раз");await closed();await waitFrame('!!document.querySelector("#feed .entry .actions button")');
    await waitSite('window.sends.length===1 && document.querySelector("#working").hidden');
    await fb("Забрать ответ с сайта","#feed");await fb("Сохранить ответ");await closed();
    await waitFrame('document.querySelectorAll("[data-action]").length===3');assert.deepEqual(writes,[]);
    await fb("Применить",'[data-action="a2"]');await waitFrame('document.querySelector(\'[data-action="a2"] small\').textContent.includes("Применено")');
    assert.deepEqual(writes,["Second"]);assert.match(modules.Second,/updated = 2/);
    await until('(()=>{const f=document.querySelector("#frame-box iframe"),r=f.getBoundingClientRect();return r.width>400 && r.height>300 && document.elementFromPoint(r.x+80,r.y+55)===f;})()');
    if(process.env.RNOW_SCREENSHOTS){
      const dest=path.resolve(process.env.RNOW_SCREENSHOTS);await fs.mkdir(dest,{recursive:true});
      await call("Page.bringToFront");await frameEval('document.querySelector("[data-action=a2]").scrollIntoView({block:"center"})');
      await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
      const {data}=await call("Page.captureScreenshot",{format:"png",fromSurface:true});
      await fs.writeFile(path.join(dest,"05-web-chat.png"),Buffer.from(data,"base64"));
    }
    await fb("Исходный ответ","#feed");assert.equal(await frameEval('document.querySelector("#feed .entry section pre").textContent'),raw);
    await call("Page.navigate",{url:studio});await until('!!document.getElementById("ws-area-name")?.textContent');await click("studio-view");await until('document.getElementById("project")?.options.length>0');await click("chat");
    await waitFrame('document.querySelectorAll("[data-action]").length===3');
    assert.equal(await frameEval('document.querySelectorAll("[data-action] .diff").length'),3);
    assert((await frameEval('document.querySelector(\'[data-action="a2"] small\').textContent')).includes("Применено"));
    await fb("Исходный ответ","#feed");assert.equal(await frameEval('document.querySelector("#feed .entry section pre").textContent'),raw);
    assert.equal(await site("window.sends.length"),1);console.log("PASS browser / visual picker, full book context, single send, apply only second of three VBA suggestions, reopen raw reply and receipts (test Office transport)");

    await fb("Предложения","#feed");await frameEval('document.querySelector("textarea[aria-label=\'Что проверить?\']").value="Формы"');await fb("Добавить ответы в следующее сообщение","#feed");
    await waitFrame('document.querySelector("#message").value.includes("Формы")');
    for(const [type,label,value] of [["guide"],["capabilities"],["vendor","Библиотека","pdf-lib"],["studio","Проект","Мой плагин"],["plugin","Имя будущего плагина","Новый блокнот"]]){
      await fc("context");await dlgTitle("Добавить контекст");await field("Что добавить",type);if(label)await field(label,value);await fb("Добавить");await closed();
    }
    await fc("site-settings");await field("Полный URL",alt);await fb("Открыть сайт");await waitFrame('document.querySelector("#dialog-error").textContent.includes("Войдите")');
    await fb("Привязать открытый диалог");await closed();
    await fc("preview");await dlgTitle("Проверить отправку");
    const prompt=await frameEval('document.querySelector("#dialog-body pre").textContent');
    assert.match(prompt,/Новый блокнот/);assert.match(prompt,/RNPlugin.describe/);assert.match(prompt,/pdf-lib@1.17.1/);assert.match(prompt,/my.plugin|Мой плагин/i);
    const ref=JSON.parse(prompt.split("Контекст\n")[1].split("\n\nСообщение")[0]).find(c=>c.kind==="plugin").target;
    const files=require("../../web/plugins/studio/project.js").fresh("Новый блокнот","my.notebook").draft;
    const fixed="Готово\n```rnow-review\n"+JSON.stringify({schemaVersion:1,questions:[],actions:[{id:"make",kind:"plugin.create",label:"Черновик блокнота",target:ref,files}]})+"\n```";
    await site('window.nextReply="неверный ответ"');await fb("Отправить один раз");await closed();await waitSite('window.sends.length===1 && document.querySelector("#working").hidden');
    await fb("Забрать ответ с сайта","#feed");await fb("Сохранить ответ");await closed();
    await fb("Исправить копию","#feed");await field("Текст для повторного разбора",fixed);await fb("Разобрать копию");await closed();
    await waitFrame('!!document.querySelector("[data-action=make]")');assert.equal(await frameEval('document.querySelectorAll("[data-action=make] strong").length'),Object.keys(files).length);
    await fb("Применить","[data-action=make]");await waitFrame('document.querySelector("[data-action=make] small").textContent.includes("Применено")');
    const created=await evaluate('(async()=>{const db=RNowProject.openBrowserStore();const r=await db.load("Новый блокнот");await db.close();return r.value;})()');
    assert.deepEqual(created.draft,files);assert.equal(created.active,null);
    await fb("Исходный ответ","#feed .entry:last-child");assert.equal(await frameEval('document.querySelector("#feed .entry:last-child section pre").textContent'),"неверный ответ");
    console.log("PASS browser / questions, existing plugin, vendor, actual capabilities and authoring guide, local repair, reviewed creation of an inactive Studio draft");
    await click("home-view");await until('document.body.classList.contains("workspace-mode")');
    await evaluate('const msg=document.querySelector("#ws-message");msg.value="Ответ по выбранному контексту";msg.dispatchEvent(new Event("input"))');
    await click("ws-prepare");await until('!document.getElementById("ws-dock").hidden && !document.querySelector("#workspace[aria-busy]")');
    await evaluate('[...document.querySelectorAll("#ws-review button")].find(b=>b.textContent==="В веб-чат").click()');
    await waitFrame('document.querySelector("#message")?.value==="Ответ по выбранному контексту" && !document.body.hasAttribute("aria-busy")');
    await fc("site-settings");await field("Полный URL",alt);await fb("Открыть сайт");
    await waitFrame('document.querySelector("#dialog-error").textContent.includes("Войдите")');
    await fb("Привязать открытый диалог");await closed();
    const returned="Исходный ответ из внешнего диалога.";
    await site("window.nextReply="+JSON.stringify(returned));await fc("preview");await fb("Отправить один раз");await closed();
    await waitSite('window.sends.length===1 && document.querySelector("#working").hidden');
    await fb("Забрать ответ с сайта","#feed");await fb("Сохранить ответ");await closed();
    await fb("Открыть ответ в мастерской","#feed");await until('document.body.classList.contains("workspace-mode") && document.querySelector("#ws-review").innerText.includes("Исходный ответ из внешнего диалога.")');
    assert.deepEqual(writes,["Second"]);
    console.log("PASS browser / prepared workspace request through external site and original reply back to its workspace turn");
    await call("Page.navigate",{url:base+"/web/diagnostics/stream.html"});await until('typeof document.querySelector("#run")?.onclick === "function"');
    await click("run");await until('/PASS|FAIL/.test(document.querySelector("#result")?.textContent)',45000);
    assert.match(await evaluate('document.getElementById("result").textContent'),/PASS · 32 МиБ/);
    assert.deepEqual(byteFixture.counts,{writes:128,reads:128});
    console.log("PASS browser / 32 MiB diagnostic via 128 binary PUTs and 128 GETs with real Chrome fetch and a test file service");
    await call("Page.removeScriptToEvaluateOnNewDocument",{identifier});bindings.delete(name);
  }finally{await service.dispose();await call("Target.closeTarget",{targetId});sim.close();other.close();}
};
