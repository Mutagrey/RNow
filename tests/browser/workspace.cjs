const assert=require("node:assert/strict");
const fs=require("node:fs/promises");
const path=require("node:path");

module.exports=async function ({call,evaluate,until,click,base,bindings,byteFixture}) {
  const studio=base+"/web/plugins/studio/index.html";
  const q=JSON.stringify, css=s=>"document.querySelector("+q(s)+")";
  const ready=()=>until('!!document.querySelector("#ws-area-name")?.textContent && !document.querySelector("#workspace").hasAttribute("aria-busy")');
  const press=async(scope,label,selector="button")=>{
    const code='[...document.querySelectorAll('+q(scope+" "+selector)+')].find(n=>n.textContent==='+q(label)+')';
    await until('!!('+code+')');await evaluate(code+".click()");await ready();
  };
  const type=async(sel,value)=>evaluate('(()=>{const n='+css(sel)+';n.value='+q(value)+';n.dispatchEvent(new Event("input",{bubbles:true}));})()');
  const set=async(id)=>{await click(id);await ready();};
  const expand=(label)=>press("#ws-tree",label,"summary");
  const attach=async(label)=>{await set("ws-attach");await press("#panel-body",label);};
  const selectFile=name=>press("#ws-tree",name);
  const add=()=>set("ws-add-context");
  const shot=async(name)=>{
    if(!process.env.RNOW_SCREENSHOTS)return;
    const dest=path.resolve(process.env.RNOW_SCREENSHOTS);await fs.mkdir(dest,{recursive:true});
    const {data}=await call("Page.captureScreenshot",{format:"png",fromSurface:true});await fs.writeFile(path.join(dest,name+".png"),Buffer.from(data,"base64"));
  };
  await call("Page.navigate",{url:studio});await ready();
  assert(await evaluate('document.querySelector("#workspace").getBoundingClientRect().height>300'));
  // Substitute only the OS picker. Reads and conditional writes use actual Chromium file handles.
  await evaluate(`(async()=>{
    const fs=await navigator.storage.getDirectory(),dir=await fs.getDirectoryHandle("Отчёт",{create:true});
    const files={"index.html":'<h1>Старт</h1><script src="app.js"></script>',"app.js":'document.querySelector("h1").textContent="Отчёт за март";',"style.css":"h1 {font-size: 21px}","settings.json":"{}",
      "Правила.md":"# Личные заметки\\nНе передавать в модель\\n## Округление\\nДо двух знаков. [[Ставки]]\\n## Внутреннее\\nСекрет",
      "Ставки.md":"# Ставки\\n[Правила](Правила.md)"};
    for(const [path,body] of Object.entries(files)){const f=await dir.getFileHandle(path,{create:true}),w=await f.createWritable();await w.write(body);await w.close();}
    window.showDirectoryPicker=async()=>dir;window.showOpenFilePicker=async()=>[await dir.getFileHandle("Ставки.md")];
    window.wsRead=async name=>(await (await dir.getFileHandle(name)).getFile()).text();
  })()`);
  await attach("Папка");await expand("Отчёт");await selectFile("app.js");
  assert.equal(await evaluate(css("#shell-title")+'.textContent'),"Отчёт / app.js");
  await evaluate('document.querySelector("#ws-document .CodeMirror").CodeMirror.setValue(\'document.querySelector("h1").textContent="Отчёт за апрель";\')');
  await press("#ws-tools","Просмотр");await until(css("#ws-document iframe")+'?.srcdoc.includes("Отчёт за апрель")');
  assert.equal(await evaluate(css("#ws-document iframe")+'.getAttribute("sandbox")'),"allow-scripts");
  assert(await evaluate('wsRead("app.js").then(v=>v.includes("март"))'));
  await press("#ws-tools","Сохранить");assert(await evaluate('wsRead("app.js").then(v=>v.includes("апрель"))'));
  await add();await press("#ws-tools","Код");
  await click("plugin-add");await until('document.querySelector("#plugin-menu").matches(":popover-open")');
  await shot("00-plugin-rail");await click("plugin-add");await selectFile("Правила.md");
  await evaluate('const s=document.querySelector("#ws-tools select");s.selectedIndex=2;s.dispatchEvent(new Event("change"));');await add();
  await press("#ws-rail","Поиск");await type("#ws-query","двух знаков");await set("ws-find");
  assert.match(await evaluate(css("#ws-results")+'.innerText'),/Правила.md · 4/);
  await press("#ws-rail","Wiki");await until('!!document.querySelector("#ws-graph canvas")');
  assert.match(await evaluate(css("#ws-tools")+'.innerText'),/2 связей/);
  await shot("02-wiki");
  await call("Emulation.setDeviceMetricsOverride",{width:420,height:800,deviceScaleFactor:1,mobile:false});
  assert(await evaluate('document.documentElement.scrollWidth<=innerWidth && document.querySelector("#ws-context").getBoundingClientRect().right<=innerWidth'));
  await call("Emulation.clearDeviceMetricsOverride");
  await press("#ws-rail","Источники");await attach("Файл");await until(css("#ws-count")+'.textContent==="2"');
  // Selecting or opening another root never adds anything implicitly.
  await press("#ws-tabs","Правила.md");await set("ws-prompts");await type("#panel-body textarea","Учитывай правила проекта.");
  await evaluate('[...document.querySelectorAll("#panel-body input")].at(-1).value="Для отчёта"');await press("#panel-body","Сохранить в библиотеку");
  await press("#panel-body","Использовать в запросе");
  await type("#ws-message","Проверь вывод отчёта");await set("ws-prepare");await press("#ws-review","Копировать запрос");
  if(await evaluate('document.getElementById("panel").open'))await click("dismiss");
  const prompt=await evaluate(css("#ws-review pre")+'.textContent');
  assert.match(prompt,/T1/);assert.match(prompt,/До двух знаков/);assert.match(prompt,/Учитывай правила/);assert.doesNotMatch(prompt,/Не передавать|Секрет/);
  await press("#ws-review","Вставить ответ");const raw="Две правки\n```rnow-review\n"+JSON.stringify({schemaVersion:1,questions:[],actions:[
    {id:"first",kind:"replace",label:"Заголовок",target:"T1",anchor:"Отчёт",text:"Итог"},
    {id:"second",kind:"replace",label:"Период",target:"T1",anchor:"апрель",text:"май"}]})+"\n```";
  await type("#ws-paste",raw);await press("#panel-body","Сохранить и разобрать");
  assert.equal(await evaluate('document.querySelectorAll(".ws-card").length'),2);
  assert.match(await evaluate('wsRead("app.js")'),/апрель/);
  await press('.ws-card[data-action="second"]',"Применить");assert.match(await evaluate('wsRead("app.js")'),/Отчёт за май/);
  assert.doesNotMatch(await evaluate('wsRead("app.js")'),/Итог/);
  await shot("01-workspace");
  await call("Page.navigate",{url:studio});await ready();await set("ws-open-dock");await press("#ws-review","Исходный ответ");
  assert.equal(await evaluate(css("#ws-review pre")+'.textContent'),raw);
  await press("#ws-review","Предложения");assert.match(await evaluate(css('.ws-card[data-action="second"]')+'.textContent'),/Применено/);
  await set("ws-prepare");await press("#ws-review","В веб-чат");
  await until(`(async()=>{const db=RNowProject.openBrowserStore("rnow.review.v1");try{for(const k of await db.list())if(k.endsWith(".chat.json")){const r=(await db.load(k)).value;
    if(r.draft?.text==="Проверь вывод отчёта")return r.turns.length===0 && r.draft.sources.length===2 && r.instructions==="Учитывай правила проекта.";}return false;}finally{await db.close();}})()`);
  console.log("PASS browser / multi-root workspace, real file edit and HTML preview, Markdown selection and graph, manual response, selective apply, persisted receipts and explicit chat handoff");
  await click("home-view");await ready();
  await evaluate('const src=document.createElement("script");src.src="../../vendor/pdf-lib/pdf-lib.min.js";document.head.append(src)');
  await until('!!window.PDFLib');
  await evaluate(`(async()=>{
    const root=await navigator.storage.getDirectory(),pdf=await PDFLib.PDFDocument.create();
    for(const label of ["First page","Second page"])pdf.addPage([400,300]).drawText(label,{x:50,y:150,size:25});
    const file=await root.getFileHandle("sample.pdf",{create:true}),writer=await file.createWritable();await writer.write(await pdf.save());await writer.close();
    window.showOpenFilePicker=async()=>[file];
  })()`);
  await attach("Файл");await until('!!document.querySelector("#ws-tools input[type=number]")');
  await evaluate('const page=document.querySelector("#ws-tools input[type=number]");page.value=2;page.dispatchEvent(new Event("change"))');
  await press("#ws-tools","Страницу в контекст");
  assert(await evaluate(`(async()=>{const db=RNowProject.openBrowserStore("rnow.workspace.v1");try{const rec=await db.load("area/default");
    const s=rec.value.draft.sources.find(v=>v.filename==="sample-p2.pdf");
    return (await PDFLib.PDFDocument.load(s.base64)).getPageCount()===1 && s.writable===false;}finally{await db.close();}})()`));
  await click("ws-close-dock");
  if(process.env.RNOW_SCREENSHOTS)await new Promise(resolve=>setTimeout(resolve,1100));
  await shot("04-pdf");
  console.log("PASS browser / local PDF attachment contains only the explicitly selected page");
  await click("studio-view");await until('!document.body.classList.contains("workspace-mode")');
  const project=async name=>{
    await click("plugin-add");await click("create");await until('document.querySelector("#panel[open] input")!==null');
    await type("#panel-body input",name);await press("#panel-body","Создать");
    await until('document.getElementById("project").value==='+q(name)+' && !document.querySelector("#panel").open');
    await press("#tree","app.js");
  };
  const codeEdit=value=>evaluate('document.querySelector("#editor .CodeMirror").CodeMirror.setValue('+q(value)+');document.querySelector("#editor .CodeMirror").CodeMirror.replaceRange(" ",{line:0,ch:0})');
  await project("Форматирование");await codeEdit('globalThis.formatReport=()=>"Итог по проекту";');
  await click("save");await until('document.getElementById("save").disabled && !document.querySelector("#editor").inert');
  await click("libraries");await until('!!document.querySelector("#panel[open] select")');
  await evaluate('[...document.querySelectorAll("#panel-body label")].find(l=>l.textContent==="ID библиотеки").querySelector("input").value="team.report"');
  await press("#panel-body","Опубликовать библиотеку");await until('!document.querySelector("#panel").open');
  await project("Страница отчёта");await codeEdit('document.querySelector("h1").textContent=formatReport();parent.postMessage({libraryExample:document.querySelector("h1").textContent},"*");');
  await evaluate('window.addEventListener("message",e=>{if(e.source===document.querySelector("#frame-box iframe")?.contentWindow && e.origin==="null" && e.data?.libraryExample)window.receivedLibraryExample=e.data.libraryExample;})');
  await click("libraries");await until('[...document.querySelectorAll("#panel-body .row")].some(r=>r.textContent.includes("team.report"))');
  await evaluate('[...document.querySelectorAll("#panel-body .row")].find(r=>r.textContent.includes("team.report")).querySelector("button").click()');
  await click("preview");await until('document.querySelector("#frame-box iframe")?.srcdoc.includes("globalThis.formatReport")');
  await until('window.receivedLibraryExample==="Итог по проекту"');
  await click("source");await click("save");await until('!document.getElementById("dirty").textContent');
  console.log("PASS browser / published local library executes in a different plugin sandbox with its exact version");

  // Real workspace UI and byte transfers with an explicitly substituted Excel adapter.
  const contract=require("../../config/bridge.json"),{randomUUID}=require("node:crypto"),name="RNowChatTestRequest";
  let code="Public Sub Total()\n  amount = 1\nEnd Sub",rev="v1",count=0,siteCalls=0;
  const book={id:"ws-book",name:"Бюджет.xlsm",identity:"book-fixture",kind:"workbook",write:true};
  const folder={id:"ws-folder",name:"Материалы",identity:"folder-fixture",kind:"folder",write:true};
  const Project=require("../../web/plugins/studio/project.js");
  const folderPlugin=Project.activate(Project.fresh("Сводка бюджета"),{});
  const releasedFolders=[];
  let pluginPicks=0, pickingPlugin=false;
  const files={"index.html":"<h1>Бюджет</h1>","app.js":"const year = 2026;","report.css":"body { margin: 0; }","settings.json":"{}","policy.md":"# Сводка\n## Расчёт\nПо кварталам.\n## Частное\nНе включать"};
  const fileRevs=Object.fromEntries(Object.keys(files).map(k=>[k,"missing"]));
  for(const [k,v] of Object.entries({...files,[Project.fileName]:JSON.stringify(folderPlugin)})){
    const target={binding:"review-history",path:"ws-"+k,size:Buffer.byteLength(v),expectedRevision:"missing"};
    const lease=await byteFixture.command("files.openWrite",target);
    const res=await fetch(base+lease.url+"0",{method:"PUT",body:v});assert(res.ok);
    fileRevs[k]=(await byteFixture.command("files.commit",{lease:lease.lease})).revision;
  }
  await call("Runtime.addBinding",{name});
  bindings.set(name,async ev=>{
    const req=JSON.parse(ev.payload),p=req.params;let result,error;
    try{
      if(req.method==="app.info")result={commands:contract.operations,version:"workspace-test",protocolVersion:1,pageId:"ws-page",sessionId:"ws-session",binding:book.id,capabilities:{read:true,vbaRead:true,vbaWrite:true,chat:false}};
      else if(req.method==="resources.describe")result=book;
      else if(req.method==="resources.list")result={items:[book]};
      else if(req.method==="resources.attach")result=pickingPlugin?{...folder,id:"studio-folder-"+(++pluginPicks),identity:"plugin-folder"}:folder;
      else if(req.method==="resources.detach" && p.binding.startsWith("studio-folder-")){releasedFolders.push(p.binding);result={};}
      else if(req.method==="excel.sheets"){assert.equal(p.binding,book.id);result={sheets:[{name:"Продажи"}]};}
      else if(req.method==="excel.objects")result={items:[{kind:"table",name:"Итоги",address:"B2:B3"},{kind:"chart",name:"Продажи по месяцам",anchor:"D2",chartType:51}]};
      else if(req.method==="excel.selection")result={available:true,sheet:"Продажи",address:"B2:B3"};
      else if(req.method==="excel.readRange"){assert.equal(p.binding,book.id);result={revision:"cells0",values:[[20],[35]]};}
      else if(req.method==="vba.modules")result={items:[{name:"Расчёт",type:1},{name:"КлассОтчёта",type:2},{name:"ФормаВвода",type:3},{name:"ЭтаКнига",type:100}]};
      else if(req.method==="vba.read")result={size:code.length,text:code.slice(p.offset),revision:rev};
      else if(req.method==="vba.checkWrite"||req.method==="vba.write"){
        assert.equal(p.binding,book.id);assert.equal(p.expectedRevision,rev);
        if(req.method==="vba.write"){code=code.slice(0,p.start)+p.text+code.slice(p.start+p.count);count++;rev=randomUUID();}result={revision:rev};
      }
      else if(req.method==="files.list" && p.binding===folder.id)result={items:Object.keys(files).map(name=>({name,kind:"file"}))};
      else if(req.method==="files.openRead" && p.binding===folder.id)result=await byteFixture.command(req.method,{binding:"review-history",path:"ws-"+p.path});
      else if(req.method==="files.openRead" && p.binding.startsWith("studio-folder-")){
        assert(!releasedFolders.includes(p.binding));assert.equal(p.path,Project.fileName);
        result=await byteFixture.command(req.method,{binding:"review-history",path:"ws-"+p.path});
      }
      else if(req.method.startsWith("chat.")){siteCalls++;throw Error("Chat must stay off");}
      else result=await byteFixture.command(req.method,p);
    }catch(e){error={code:e.code||"FIXTURE",message:e.message};}
    await evaluate("window.RNowChatTestReply?.("+q({v:1,id:req.id,ok:!error,...(error?{error}:{result})})+")").catch(()=>{});
  });
  const hook=await fs.readFile(path.join(__dirname,"chat-fixture.js"),"utf8");
  const {identifier}=await call("Page.addScriptToEvaluateOnNewDocument",{source:hook});
  await evaluate('localStorage.setItem("rnow.workspace.last","area/windows-test")');
  try{
    await call("Page.navigate",{url:studio});await ready();await expand("Бюджет.xlsm");await expand("Листы");await expand("Продажи");
    await press("#ws-tools","Выделение Excel");await add();
    await selectFile("Продажи по месяцам");assert.match(await evaluate(css("#ws-document")+'.textContent'),/D2/);
    await expand("VBA");await selectFile("Расчёт");await add();await attach("Папка");await expand("Материалы");await selectFile("policy.md");
    await evaluate('const s=document.querySelector("#ws-tools select");s.selectedIndex=2;s.dispatchEvent(new Event("change"))');await add();
    assert.equal(await evaluate('document.querySelectorAll("#ws-tree button[title^=\'Форма VBA\'] svg").length'),1);
    assert.equal(await evaluate('document.querySelectorAll("#ws-tree button[title^=\'Класс VBA\'] svg").length'),1);
    await type("#ws-message","Проверь расчёт продаж");await set("ws-prepare");
    const p=await evaluate(css("#ws-review pre")+'.textContent');assert.match(p,/По кварталам/);assert.match(p,/amount = 1/);assert.match(p,/35/);assert.doesNotMatch(p,/Не включать/);
    await press("#ws-review","Вставить ответ");await type("#ws-paste","```rnow-review\n"+JSON.stringify({schemaVersion:1,questions:[],actions:[{id:"fix",kind:"replace",target:"T2",label:"Исправить расчёт",anchor:"amount = 1",text:"amount = 2"}]})+"\n```");
    await press("#panel-body","Сохранить и разобрать");assert.equal(count,0);await press(".ws-card","Применить");assert.equal(count,1);assert.match(code,/amount = 2/);assert.equal(siteCalls,0);
    await press("#ws-tabs","Расчёт");await shot("03-excel-fixture");
    console.log("PASS browser + explicit Excel fixture / pinned workbook and folder, table/chart tree, range, VBA, wiki section, manual round trip with chat disabled");

    pickingPlugin=true;
    const plugin=css('#plugin-rail button[aria-label="Сводка бюджета"]');
    for(let i=0;i<2;i++){
      await click("plugin-add");await click("folder");
      await until('!document.body.classList.contains("plugin-mode") && document.getElementById("status").value==="Папка · Материалы" && '+plugin);
      await evaluate(plugin+'.click()');await until('document.body.classList.contains("plugin-mode") && document.querySelector("#frame-box iframe").title==="Сводка бюджета"');
    }
    assert.equal(await evaluate('document.querySelectorAll(\'#plugin-rail [aria-label="Сводка бюджета"]\').length'),1);
    assert.equal(pluginPicks,2);assert.deepEqual(releasedFolders,["studio-folder-2"]);
    console.log("PASS browser + explicit Excel fixture / repeated plugin folder selection keeps the original binding and releases the duplicate");
  }finally{await call("Page.removeScriptToEvaluateOnNewDocument",{identifier});bindings.delete(name);}
};
