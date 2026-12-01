"use strict";
window.RNowWorkspaceUI = async function (options) {
  const {host,resources,loadLibrary,report,dialog,body,el,openChat}=options;
  const $=id=>document.getElementById(id),W=RNowWorkspace;
  const sources=RNowSources.create(options), store=RNowProject.openBrowserStore("rnow.workspace.v1");
  const journal=RNowJournal.create(store), live=new Map();
  let current, queue=Promise.resolve(),timer, busy=false, task, documents, review, section="sources";
  const record=()=>current.state;
  const fresh=name=>({schemaVersion:1,name,roots:[],draft:W.draft(),turns:[]});
  function save(){
    clearTimeout(timer);timer=null;
    const area=current;
    const job=queue.then(async()=>{
      if(area.conflict)throw Error("Переоткройте рабочую область для сверки изменений.");
      try{area.revision=await journal.save(area.key,area.state,area.revision);}
      catch(e){if(e.code==="CONFLICT")area.conflict=true;throw e;}
    });
    queue=job.catch(()=>{});return job;
  }
  function run(fn){return async(...args)=>{
    if(busy)return;busy=true;$("workspace").setAttribute("aria-busy","true");
    try{await fn(...args);}catch(e){if(e.name!=="AbortError")report(e.message||String(e),true);}
    finally{busy=false;$("workspace").removeAttribute("aria-busy");}
  };}
  const button=(label,fn)=>{const b=el("button",label);b.type="button";b.onclick=run(fn);return b;};
  function field(label,value="",type="input"){
    const l=el("label",label),f=el(type);f.value=value;l.append(f);body.append(l);return f;
  }
  const close=()=>$("panel").close();
  function authorizeWrites(){if(current.conflict)throw Error("Конфликт рабочей области. Откройте её снова перед записью.");}
  async function choose(source){
    W.add(record().draft,source);await save();chips();report("Добавлено в контекст.");
  }
  function chips(){
    const list=$("ws-chips"),d=record().draft;list.replaceChildren();$("ws-count").textContent=String(d.sources.length);
    if(!d.sources.length){const p=el("p","Откройте документ и выберите «В контекст».");p.className="ws-muted";list.append(p);}
    for(const s of d.sources){
      const row=el("div");row.className="ws-chip";const remove=button("×",async()=>{d.sources=d.sources.filter(v=>v.ref!==s.ref);await save();chips();});
      remove.setAttribute("aria-label","Убрать "+s.name);
      const inspect=button(s.ref+" · "+s.name,()=>{dialog(s.name);body.append(el("pre",s.mode==="original"?s.filename:s.text??JSON.stringify(s.values??s.versions,null,2)));});
      inspect.prepend(RNowFileIcons.draw(s));row.append(inspect,remove);list.append(row);
    }
    $("ws-prompts").textContent="Промпт и навыки"+(d.instructions || d.skills.length?" · выбраны":"");
    $("ws-message").value=d.message;
  }
  async function prompts(){
    dialog("Промпт и навыки");
    const keys=(await store.list()).filter(k=>k.startsWith("prompt/"));
    const picker=field("Сохранённый набор","","select");picker.append(new Option("Свой набор",""),...keys.map(k=>new Option(k.slice(7),k)));
    const d=record().draft,instructions=field("Системный промпт",d.instructions,"textarea"),skills=field("Навыки · один на строку",d.skills.join("\n"),"textarea");
    picker.onchange=run(async()=>{if(!picker.value)return;const rec=await store.load(picker.value);instructions.value=rec.value.instructions;skills.value=rec.value.skills.join("\n");});
    const value=()=>({instructions:instructions.value,skills:skills.value.split("\n").map(s=>s.trim()).filter(Boolean)});
    const name=field("Название нового набора");
    body.append(button("Сохранить в библиотеку",async()=>{
      if(!name.value.trim())throw Error("Введите название набора.");
      const key="prompt/"+name.value.trim();await store.save(key,{schemaVersion:1,...value()},"missing");
      picker.add(new Option(name.value.trim(),key,true,true));report("Набор сохранён.");
    }),button("Использовать в запросе",async()=>{Object.assign(d,value());await save();chips();close();}));
  }
  async function reference(){
    dialog("Материалы для разработки");
    const {vendors,projects}=await sources.api.library();
    const take=async args=>{for(const s of await sources.capture(args))W.add(record().draft,s);await save();chips();close();};
    body.append(button("Возможности системы",()=>take({type:"capabilities"})),button("Как создавать плагины",()=>take({type:"guide"})));
    const vendor=field("Vendor-библиотека","","select");for(const v of vendors)vendor.append(new Option(v.id+"@"+v.version,v.id));
    const contents=field("Приложить локальные исходники");contents.type="checkbox";
    body.append(button("Добавить библиотеку",()=>take({type:"vendor",name:vendor.value,includeSource:contents.checked})));
    const local=field("Библиотека RNow","","select"),packages=options.libraries.packages.filter(p=>p.kind==="library");
    packages.forEach((p,i)=>local.add(new Option(p.id+"@"+p.version,i)));
    body.append(button("Добавить библиотеку RNow",()=>{const p=packages[Number(local.value)];return take({type:"library",name:p.id,version:p.version,includeSource:contents.checked});}));
    if(projects.length){
      const project=field("Исходники целого плагина","","select");
      for(const name of projects)project.add(new Option(name,name));
      body.append(button("Добавить проект",async()=>{
        const spec=live.get("studio:"+project.value)||await sources.attach({kind:"studio",name:project.value,write:false});
        const items=await sources.capture({type:"project",owner:spec.identity});
        for(const s of items)W.add(record().draft,{...s,connection:spec});
        await remember(spec);chips();close();
      }));
    }
    const name=field("Название нового плагина");
    body.append(button("Разрешить создание черновика",()=>take({type:"plugin",name:name.value.trim()})));
  }
  const nodeFor=r=>({owner:r.identity,kind:r.kind,name:r.name,path:""});
  const sorted=items=>items.sort((a,b)=>(b.kind==="folder")-(a.kind==="folder")||a.name.localeCompare(b.name,"ru"));
  const branch=n=>["studio","folder","workbook","sheets","modules","sheet"].includes(n.kind);
  async function selectGroup(n) {
    const choices=[];
    async function list(parent,depth){
      if(depth>12)throw Error("Выберите папку ближе к нужным файлам.");
      for(const item of sorted(await sources.entries(parent))){
        if(item.name.startsWith(".")||item.name==="node_modules")continue;
        if(item.kind==="folder")await list({...item,owner:n.owner},depth+1);
        else if(item.kind==="vba"||W.textFile.test(item.path||item.name))choices.push(item);
        if(choices.length>256)throw Error("Больше 256 источников. Выберите вложенную папку.");
      }
    }
    await list(n,0);dialog("Выбрать материалы");
    const inputs=choices.map(item=>{const box=el("input"),label=el("label");box.type="checkbox";label.className="ws-check";label.append(box,document.createTextNode(item.path||item.name));return {item,box,label};});
    body.append(button("Выбрать все",()=>inputs.forEach(i=>i.box.checked=true)),...inputs.map(i=>i.label));
    body.append(button("Добавить выбранные",async()=>{
      const draft=structuredClone(record().draft);
      for(const {item,box} of inputs)if(box.checked){
        const [s]=await sources.capture({...item,owner:n.owner,type:item.kind});
        W.add(draft,{...s,connection:live.get(n.owner)});
      }
      record().draft=draft;await save();chips();close();
    }));
  }
  function drawNode(n){
    if(!branch(n)){
      const b=button(n.name,()=>documents.open(n));b.className="ws-leaf";b.title=RNowFileIcons.label(n)+" · "+(n.path||n.name);
      b.dataset.document=documents.key(n);b.prepend(RNowFileIcons.draw(n));
      if(n.kind!=="file" || !/\.(?:md|pdf)$/i.test(n.path||n.name))return b;
      const block=el("div"),line=el("div"),parts=el("div");line.className="ws-file-line";parts.className="ws-file-parts";parts.hidden=true;
      const toggle=button("›",async()=>{
        parts.hidden=!parts.hidden;toggle.setAttribute("aria-expanded",String(!parts.hidden));
        if(parts.hidden)return;
        parts.replaceChildren();const all=await documents.outline(n);let count=0;
        function more(){
          next.remove();
          for(const p of all.slice(count,count+50))parts.append(button(p.name,()=>documents.openPart(n,p)));
          count+=50;if(count<all.length)parts.append(next);
        }
        const next=button("Ещё",more);more();
      });
      toggle.setAttribute("aria-label","Содержание "+n.name);toggle.setAttribute("aria-expanded","false");
      line.append(toggle,b);block.append(line,parts);return block;
    }
    const wrap=el("details"),summary=el("summary",n.name),children=el("div");summary.prepend(RNowFileIcons.draw(n));wrap.append(summary,children);
    let loaded=false,pending=false;
    wrap.ontoggle=async()=>{
      if(!wrap.open||loaded||pending)return;
      const session=current;pending=true;
      try{
        if(n.kind==="sheet")await documents.open(n);
        const items=await sources.entries(n);
        if(current!==session || !wrap.isConnected)return;
        children.replaceChildren();
        if(n.kind==="sheet")children.append(button("Выбрать диапазон",()=>documents.open(n)));
        for(const e of sorted(items))children.append(drawNode({...e,owner:n.owner}));
        if(items.length && ["studio","folder","modules"].includes(n.kind))children.append(button("Выбрать материалы…",()=>selectGroup(n)));
        if(!children.childElementCount)children.append(el("small","Пусто"));
        loaded=true;
      }catch(e){children.textContent=e.message;report(e.message,true);}
      finally{pending=false;}
    };
    return wrap;
  }
  function tree(){
    const root=$("ws-tree"),previous=new Map([...root.children].map(n=>[n.dataset.source,n])),next=[];
    for(const r of record().roots){
      const signature=JSON.stringify([current.key,r,live.has(r.identity)]);
      let node=previous.get(signature);
      if(!node){node=live.has(r.identity)?drawNode(nodeFor(r)):button(r.name+" · подключить",()=>connect(r.kind,r.name,r.write,r.identity));node.dataset.source=signature;}
      next.push(node);
    }
    root.replaceChildren(...next);
    if(!record().roots.length){const p=el("p","Подключённых источников пока нет.");p.className="ws-muted";root.append(p);}
  }
  async function remember(info){
    live.set(info.identity,info);const items=record().roots;
    const i=items.findIndex(r=>r.identity===info.identity);if(i<0)items.push(info);else items[i]=info;
    tree();await save();
  }
  async function connect(kind,name,write,expected) {
    const info=await sources.attach({kind,name,write});
    if(expected && expected!==info.identity){await sources.detach(info.identity);throw Error("Выбран другой источник. Откройте исходный файл или добавьте его отдельно.");}
    await remember(info);close();if(info.kind==="file")await documents.open(nodeFor(info));
  }
  async function attach(){
    dialog("Подключить источник");
    const access=field("Доступ","","select");access.append(new Option("Чтение и запись","write"),new Option("Только чтение","read"));
    body.append(button("Папка",()=>connect("folder","",access.value==="write")),button("Файл",()=>connect("file","",access.value==="write")));
    if(host){const name=field("Имя книги Excel · пусто для активной");body.append(button("Книга Excel",()=>connect("workbook",name.value.trim(),access.value==="write")));}
    const projects=(await sources.api.library()).projects,picker=field("Проект плагина","","select");
    for(const p of projects)picker.add(new Option(p,p));
    body.append(button("Подключить проект плагина",()=>connect("studio",picker.value,access.value==="write")));
  }
  function setSection(id){
    section=id;
    if(document.body.classList.contains("workspace-mode"))
      for(const b of $("ws-rail").querySelectorAll("[data-area]"))b.setAttribute("aria-pressed",String(b.dataset.area===id));
    $("ws-side-title").textContent=({sources:"Источники",search:"Поиск",wiki:"Wiki"})[id];
    $("ws-search-form").hidden=id!=="search";$("ws-results").hidden=id!=="search";$("ws-tree").hidden=id==="search";
    if(id==="search")$("ws-query").focus();
  }
  // Walk only mounted sources on an explicit search or graph request. Never scan every cell.
  async function walk(match,visit,{wiki=false,signal}={}){
    let visited=0,skipped=0;
    async function step(n){
      signal?.throwIfAborted();if(++visited>1500)throw Error("Достигнут предел обхода. Подключите более узкую папку.");
      if(branch(n)){
        if(n.kind==="workbook" && wiki)return;
        if(n.kind==="sheet"){if(!wiki)await visit(n,null);return;}
        if(n.kind==="folder" && /^(?:\.|node_modules$)/.test(n.name) && n.path)return;
        let entries;
        try{entries=await sources.entries(n);}catch(e){if(e.name==="AbortError")throw e;skipped++;return;}
        for(const child of entries)await step({...child,owner:n.owner});
      }else if(match(n)){
        let s;
        try{[s]=await sources.capture({...n,type:n.kind},signal);}catch(e){if(e.name==="AbortError")throw e;skipped++;return;}
        signal?.throwIfAborted();await visit(n,s);
      }
    }
    for(const r of live.values())await step(nodeFor(r));return skipped;
  }
  async function collectNotes(){
    const notes=[];const skipped=await walk(n=>/\.md$/i.test(n.path||n.name),(n,s)=>notes.push({...n,text:s.text}),{wiki:true,signal:options.signal});
    return {notes,skipped};
  }
  async function search(){
    const query=$("ws-query").value.trim().toLocaleLowerCase();if(!query)return;
    const out=$("ws-results");out.replaceChildren();const ctrl=new AbortController();task?.abort();task=ctrl;
    const signal=AbortSignal.any([ctrl.signal,options.signal]);$("ws-stop").hidden=false;
    let count=0;
    try{
      const skipped=await walk(n=>n.kind==="vba"||W.textFile.test(n.path||n.name),(n,s)=>{
        function hit(line,value){if(count>=150)return;const b=button(n.name+(line===undefined?"":" · "+(line+1)),()=>documents.open(n,line));b.prepend(RNowFileIcons.draw(n));if(value)b.append(el("small",value.trim().slice(0,140)));out.append(b);count++;}
        if(n.name.toLocaleLowerCase().includes(query))hit();
        if(s)for(const [i,line] of s.text.split(/\r\n?|\n/).entries()){if(count>=150)break;if(line.toLocaleLowerCase().includes(query))hit(i,line);}
      },{signal});
      out.prepend(el("small","Совпадений · "+count+(count>=150?" (первые 150)":"")+(skipped?" · пропущено "+skipped:"")));
    }finally{$("ws-stop").hidden=true;task=null;}
  }
  async function areas(){
    dialog("Рабочие области");
    for(const id of (await store.list()).filter(k=>k.startsWith("area/"))){
      const rec=await store.load(id);body.append(button(rec.value.name,async()=>{if(await switchTo(id)){close();}}));
    }
    const name=field("Название новой области");
    body.append(button("Создать область",async()=>{
      if(!name.value.trim())throw Error("Введите название.");
      if(await switchTo("area/"+crypto.randomUUID(),name.value.trim()))close();
    }));
    if(record().roots.length){
      const source=field("Подключённый источник","","select");
      for(const r of record().roots)source.add(new Option(r.name,r.identity));
      body.append(button("Отключить источник",async()=>{
        if(documents.hasDirty())throw Error("Сохраните открытые правки перед отключением.");
        await sources.detach(source.value);live.delete(source.value);record().roots=record().roots.filter(r=>r.identity!==source.value);
        documents.reset();documents.empty(attach);tree();await save();close();
      }));
    }
  }
  async function switchTo(id,name="Моя область") {
    if(current){
      if(documents.hasDirty() && !window.confirm("Закрыть вкладки с несохранёнными изменениями?"))return false;
      if(timer && !current.conflict)await save();else await queue;
    }
    const rec=await journal.load(id);
    if(rec && (!Array.isArray(rec.value.roots)||!Array.isArray(rec.value.draft?.sources)))throw Error("Повреждена рабочая область.");
    for(const r of live.keys())await sources.detach(r);live.clear();
    current={key:id,revision:rec?.revision??"missing",state:rec?.value??fresh(name)};
    for(const r of record().roots){try{live.set(r.identity,await sources.restore(r));}catch{/* Explicit reconnect remains in the tree. */}}
    if(!rec && host?.binding){const {id:binding,...r}=await resources.describe(host.binding);await sources.restore(r);live.set(r.identity,r);record().roots.push(r);}
    if(!rec)await save();
    localStorage.setItem("rnow.workspace.last",id);$("ws-area-name").textContent=record().name;
    documents.reset();documents.empty(attach);review.reset();$("ws-tree").replaceChildren();tree();chips();setSection("sources");return true;
  }
  documents=RNowWorkspaceDocuments({sources,info:id=>live.get(id),choose,collectNotes,loadLibrary,report,el,button,run});
  const io={
    async read(s){
      if(s.kind==="vba")await sources.api.authorize({source:s});
      if(s.kind==="plugin")await sources.api.authorize({source:s});
      return sources.read(s);
    },
    preflight(s,value,expected){authorizeWrites();documents.beforeApply(s);return sources.write({source:s,value,expected},true);},
    write(s,value,expected){authorizeWrites();return sources.write({source:s,value,expected});}
  };
  review=RNowWorkspaceReview({record,save,io,refresh:documents.refresh,report,dialog,body,button,el,run,
    async handoff(turn){
      turn.ticket ||= crypto.randomUUID();await save();
      return openChat({workspace:record().name,origin:{area:current.key,turn:turn.id,ticket:turn.ticket},message:turn.message,
        sources:structuredClone(turn.sources),instructions:turn.instructions,skills:turn.skills});
    }});
  async function receive(reply){
    const origin=reply.origin;
    if(!origin || !/^area\/(?:default|[\da-f-]{36})$/.test(origin.area))throw Error("Неизвестная область ответа.");
    const area=origin.area===current.key?current:await journal.load(origin.area);
    const state=area?.state||area?.value,turn=state?.turns.find(t=>t.id===origin.turn);
    W.receive(turn,{...reply,ticket:origin.ticket});
    if(area===current)await save();else {
      await journal.save(origin.area,state,area.revision);
      if(!await switchTo(origin.area))return false;
    }
    review.open(turn.id,"parsed");return true;
  }
  $("ws-attach").onclick=run(attach);$("ws-areas").onclick=run(areas);$("ws-prompts").onclick=run(prompts);$("ws-reference").onclick=run(reference);
  $("ws-message").oninput=()=>{record().draft.message=$("ws-message").value;clearTimeout(timer);timer=setTimeout(()=>save().catch(e=>report(e.message,true)),300);};
  $("ws-message").onblur=()=>{if(timer)save().catch(e=>report(e.message,true));};
  $("ws-prepare").onclick=run(async()=>{const turn=W.freeze(record().draft,RNowReview);record().turns.push(turn);await save();review.open(turn.id,"request");});
  for(const b of $("ws-rail").querySelectorAll("[data-area]"))b.onclick=run(async()=>{options.enter();setSection(b.dataset.area);if(section==="wiki")await documents.wiki();});
  $("ws-find").onclick=run(search);$("ws-stop").onclick=()=>task?.abort();$("ws-query").onkeydown=e=>{if(e.key==="Enter")$("ws-find").click();};
  await switchTo(localStorage.getItem("rnow.workspace.last")||"area/default");
  options.signal.addEventListener("abort",()=>{task?.abort();clearTimeout(timer);documents.dispose();queue.finally(()=>store.close());},{once:true});
  return {refresh(){setSection(section);tree();return documents.refreshEditor();},suspend:documents.suspend,save,receive,hasDirty:documents.hasDirty};
};
