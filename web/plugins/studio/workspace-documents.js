"use strict";
window.RNowWorkspaceDocuments = function ({sources,info,choose,collectNotes,loadLibrary,report,el,button,run}) {
  const $=id=>document.getElementById(id), W=RNowWorkspace;
  const tabs=new Map(), area=$("ws-document"), tools=$("ws-tools");
  let active, editor, graph, url, generation=0;
  const key=n=>JSON.stringify([n.owner,n.kind,n.path||"",n.sheet,n.address,n.module,n.kind==="chart"?n.name:""]);
  function cleanup(){
    generation++;graph?.destroy();graph=null;
    if(url){URL.revokeObjectURL(url);url=null;}
    if(editor){editor.toTextArea();editor=null;}
    area.replaceChildren();tools.replaceChildren();tools.hidden=true;
  }
  function empty(attach) {
    cleanup();const c=el("div");c.className="ws-empty";c.append(el("h1","Откройте источник"),
      el("p","Работайте с файлами и книгами рядом. В запрос попадут выбранные вами фрагменты."),button("Подключить источник",attach));area.append(c);
  }
  function updateTitle() {
    if (!document.body.classList.contains("workspace-mode")) return;
    const node = active?.node, root = node && info(node.owner)?.name;
    const path = node?.path || node?.name;
    $("shell-title").textContent = path ? (root && root !== path ? root + " / " + path : path) : $("ws-area-name").textContent;
  }
  function strip(){const list=$("ws-tabs");list.replaceChildren();
    updateTitle();
    for(const t of tabs.values()){
      const b=button(t.node.name+(t.dirty?" •":""),()=>show(t));b.title=RNowFileIcons.label(t.node)+" · "+(t.node.path||t.node.name);b.prepend(RNowFileIcons.draw(t.node));
      b.setAttribute("role","tab");b.setAttribute("aria-selected",String(active===t));list.append(b);
    }
    for(const b of $("ws-tree").querySelectorAll("[data-document]"))b.setAttribute("aria-current",String(!!active && b.dataset.document===key(active.node)));
  }
  function isBinary(n){return /\.(?:pdf|png|jpe?g|gif|webp)$/i.test(n.path||n.name);}
  async function snapshot(n) {
    const connection=info(n.owner);
    if(n.kind==="chart")return {kind:"reference",name:n.sheet+" / "+n.name,owner:n.owner,connection,writable:false,text:JSON.stringify({sheet:n.sheet,name:n.name,title:n.title,chartType:n.chartType,anchor:n.anchor},null,2)};
    const type=n.kind==="table"?"range":n.kind;
    const [s]=await sources.capture({...n,type,mode:isBinary(n)?"original":"inline"});
    const name=s.name===connection.name || s.name.startsWith(connection.name+" / ")?s.name:connection.name+" / "+s.name;
    return {...s,name,connection};
  }
  async function open(n,line){
    if(n.kind==="sheet"){sheet(n);return;}
    const k=key(n);let t=tabs.get(k);
    if(!t){const s=await snapshot(n);t={node:n,source:s,value:s.text,mode:s.values?"table":s.mode==="original"?"original":/\.md$/i.test(n.path||n.name)?"markdown":n.kind==="chart"?"info":"code"};tabs.set(k,t);}
    if(line!==undefined && typeof t.value==="string"){t.mode="code";t.line=line;}
    await show(t);
  }
  function sheet(n){
    let t=tabs.get(key(n));
    if(!t){t={node:n,mode:"sheet",address:"A1"};tabs.set(key(n),t);}
    show(t);
  }
  function changed(t,value){
    t.value=value;t.dirty=value!==(t.source.text??JSON.stringify(t.source.values,null,2));strip();
    const saveButton=$("ws-save-document");if(saveButton)saveButton.disabled=!t.dirty || t.uncertain;
  }
  function code(t) {
    const field=el("textarea");field.setAttribute("aria-label","Редактор документа");area.append(field);
    const name=t.node.path||t.node.name;
    const mode=t.source.kind==="range"?"javascript":t.node.kind==="vba" || /\.(bas|cls|frm)$/i.test(name)?"vb":/\.html?$/i.test(name)?"htmlmixed":
      /\.css$/i.test(name)?"css":/\.md$/i.test(name)?"markdown":/\.(js|json)$/i.test(name)?"javascript":"text/plain";
    field.value=t.value??JSON.stringify(t.source.values,null,2);
    editor=CodeMirror.fromTextArea(field,{lineNumbers:true,lineWrapping:true,mode,readOnly:!t.source.writable});
    editor.getInputField().setAttribute("aria-label","Редактор документа");
    editor.on("change",cm=>changed(t,cm.getValue()));
    if(t.line!==undefined){editor.setCursor(t.line,0);editor.scrollIntoView({line:t.line,ch:0},50);delete t.line;}
  }
  async function reload(t,confirmDirty=true){
    if(t.dirty && confirmDirty && !window.confirm("Заменить несохранённый текст текущим содержимым источника?"))return;
    const s=await snapshot(t.node);t.source=s;t.value=s.text;t.dirty=false;t.uncertain=false;
    if(active===t)await show(t);else strip();
  }
  async function save(t) {
    if(!t.dirty)return;
    if(t.uncertain)throw Error("Сначала перечитайте источник и сверьте результат записи.");
    const s=t.source,value=s.kind==="range"?JSON.parse(t.value):t.value;
    const before=await sources.read(s);
    if(before.revision!==s.revision)throw Error("Конфликт. Источник изменился. Ваш текст сохранён в открытой вкладке.");
    const args={source:s,value,expected:s.revision};
    await sources.write(args,true);
    try{await sources.write(args);await reload(t,false);}
    catch(e){t.uncertain=true;throw e;}
    report("Изменения сохранены в источнике.");
  }
  function include(t,part) {
    if(t.dirty)throw Error("Сохраните изменения перед добавлением в контекст.");
    return choose(part||t.source);
  }
  function markdown(t) {
    const box=el("div");box.className="ws-content";
    const hs=W.sections(t.value);
    if(hs.length){
      const list=el("select");list.setAttribute("aria-label","Раздел Markdown");list.append(new Option("Весь документ",""));
      for(const h of hs)list.append(new Option(h.title,String(h.start)));
      list.value=t.section??"";
      list.onchange=()=>{t.section=list.value;box.querySelector('[data-offset="'+list.value+'"]')?.scrollIntoView({block:"nearest"});};
      tools.append(list);
    }
    const byStart=new Map(hs.map(h=>[h.start,h]));let offset=0,fence,pre;
    for(const line of t.value.match(/[^\r\n]*(?:\r\n|\n|\r|$)/g)){
      const m=/^ {0,3}(`{3,}|~{3,})(.*)/.exec(line),h=byStart.get(offset);
      if(m && !fence){fence=m[1];pre=el("pre");box.append(pre);}
      else if(m && fence && m[1][0]===fence[0] && m[1].length>=fence.length && !m[2].trim())fence=null;
      else if(fence)pre.append(document.createTextNode(line));
      else if(h){const title=el("h"+h.level,h.title);title.dataset.offset=h.start;box.append(title);}
      else if(line.trim())box.append(el("p",line.trimEnd()));
      offset+=line.length;
    }
    area.append(box);
    if(t.section)box.querySelector('[data-offset="'+t.section+'"]')?.scrollIntoView({block:"nearest"});
  }
  function table(values){
    const wrap=el("div"),grid=el("table");wrap.className="ws-content";wrap.append(grid);
    for(const row of values){const tr=el("tr");for(const value of row)tr.append(el("td",String(value??"")));grid.append(tr);}
    area.append(wrap);
  }
  async function preview(t,stamp){
    const n=t.node,root=info(n.owner),isHtml=/\.html?$/i.test(n.path||n.name);
    const entry=isHtml?(n.path||n.name):"index.html", files=Object.create(null);
    async function local(path){
      if(root.kind==="file" && path!==entry)throw Error("Подключите папку, чтобы открыть связанные файлы приложения.");
      const doc=[...tabs.values()].find(other=>other.node.owner===n.owner && (other.node.path||other.node.name)===path);
      if(doc && typeof doc.value==="string")return doc.value;
      const [s]=await sources.capture({type:"file",owner:n.owner,path});return s.text;
    }
    if(!isHtml && root.kind==="file")throw Error("Для просмотра JS и CSS подключите папку с index.html.");
    files[entry]=isHtml?t.value:await local(entry);
    const page=await RNowFrame.build(files,{entry,dependencies:{}},{packages:[]},null,{},local);
    if(generation!==stamp)return;
    const frame=el("iframe");frame.title="Предпросмотр веб-приложения";frame.setAttribute("sandbox","allow-scripts");frame.srcdoc=page.html;area.append(frame);
  }
  const bytes64=data=>Uint8Array.from(atob(data),c=>c.charCodeAt(0));
  async function original(t,stamp){
    const s=t.source,bytes=bytes64(s.base64),pdf=s.mime==="application/pdf";
    if(!pdf){url=URL.createObjectURL(new Blob([bytes],{type:s.mime}));const img=el("img");img.src=url;img.alt=t.node.name;area.append(img);return;}
    await loadLibrary("pdf-lib");if(stamp!==generation)return;
    const doc=await PDFLib.PDFDocument.load(bytes);if(stamp!==generation)return;
    const frame=el("iframe");frame.title="Документ PDF";area.append(frame);
    const page=el("input");page.type="number";page.min=1;page.max=doc.getPageCount();page.value=t.page||1;page.style.width="5em";page.setAttribute("aria-label","Страница PDF");
    async function extract(index){
      const out=await PDFLib.PDFDocument.create();const [picked]=await out.copyPages(doc,[index-1]);out.addPage(picked);return out;
    }
    let request=0;
    async function displayPage(){
      if(!page.validity.valid || !page.value)throw Error("Выберите страницу PDF.");
      const mine=++request;t.page=Number(page.value);
      const data=await (await extract(t.page)).save();
      if(stamp!==generation || mine!==request)return;
      if(url)URL.revokeObjectURL(url);
      url=URL.createObjectURL(new Blob([data],{type:s.mime}));frame.src=url+"#toolbar=0&navpanes=0&view=Fit";
    }
    page.onchange=()=>displayPage().catch(e=>report(e.message,true));
    tools.append(page,el("span","из "+page.max),button("Страницу в контекст",async()=>{
      if(!page.validity.valid || !page.value)throw Error("Выберите страницу PDF.");
      const out=await extract(Number(page.value));
      const filename=s.filename.replace(/\.pdf$/i,"")+"-p"+page.value+".pdf";
      await choose({...s,name:s.name+" · стр. "+page.value,filename,base64:await out.saveAsBase64()});
    }));
    await displayPage();
  }
  async function show(t) {
    cleanup();active=t;strip();tools.hidden=false;const stamp=generation,n=t.node,s=t.source;
    if(t.mode==="sheet"){
      const address=el("input");address.value=t.address;address.setAttribute("aria-label","Адрес диапазона");address.style.width="9em";
      tools.append(el("span",n.sheet),address,button("Открыть диапазон",()=>{t.address=address.value.trim();return open({...n,kind:"range",address:t.address,name:n.sheet+"!"+t.address});}),
        button("Выделение Excel",async()=>{const v=await sources.selection(n.owner);await open({kind:"range",owner:n.owner,sheet:v.sheet,address:v.address,name:v.sheet+"!"+v.address});}));
      const box=el("div");box.className="ws-content";box.append(el("p","Укажите адрес или откройте текущее выделение в закреплённой книге."));area.append(box);return;
    }
    const mode=(label,next)=>{const b=button(label,()=>{t.mode=next;return show(t);});b.setAttribute("aria-pressed",String(t.mode===next));return b;};
    if(s.kind==="file" && /\.md$/i.test(n.path||n.name))tools.append(mode("Текст","code"),mode("Читать","markdown"));
    if(s.kind==="range")tools.append(mode("Таблица","table"),mode("Значения","code"));
    if(s.kind==="file" && W.previewFile.test(n.path||n.name))tools.append(mode("Код","code"),mode("Просмотр","preview"));
    if(s.writable){const saveButton=button("Сохранить",()=>save(t));saveButton.id="ws-save-document";saveButton.disabled=!t.dirty||!!t.uncertain;tools.append(saveButton,button("Перечитать",()=>reload(t)));}
    const addButton=button("В контекст",()=>{
      if(t.mode==="markdown" && t.section){const h=W.sections(t.value).find(v=>String(v.start)===t.section);if(h)return include(t,W.excerpt(s,h.start,h.end,h.title));}
      if(t.mode==="code" && editor.somethingSelected() && typeof s.text==="string"){
        const from=editor.getCursor("from"),to=editor.getCursor("to");return include(t,W.excerpt(s,editor.indexFromPos(from),editor.indexFromPos(to),"строки "+(from.line+1)+"–"+(to.line+1)));
      }
      return include(t);
    });addButton.id="ws-add-context";tools.append(addButton);
    if(t.mode==="code")code(t);
    else if(t.mode==="markdown")markdown(t);
    else if(t.mode==="table")table(s.values);
    else if(t.mode==="preview")await preview(t,stamp);
    else if(t.mode==="original")await original(t,stamp);
    else area.append(el("pre",s.text));
  }
  async function wiki(){
    cleanup();active=null;strip();const stamp=generation;
    area.append(el("p","Чтение Markdown из подключённых источников…"));
    const {notes,skipped}=await collectNotes();
    if(stamp!==generation)return;
    const data=W.wikiGraph(notes);area.replaceChildren();
    if(!data.nodes.length){area.append(el("p","Подключите папку с Markdown или отдельную заметку."));return;}
    await loadLibrary("vis-network");if(stamp!==generation)return;
    const canvas=el("div");canvas.id="ws-graph";area.append(canvas);tools.hidden=false;
    tools.append(el("span",notes.length+" заметок · "+data.edges.length+" связей"+(skipped?" · часть источников пропущена":"")));
    const style=getComputedStyle(document.documentElement),color=k=>style.getPropertyValue("--"+k).trim();
    graph=new vis.Network(canvas,{nodes:data.nodes.map(({id,label})=>({id,label})),edges:data.edges.map(e=>({...e,arrows:"to"}))},{
      nodes:{shape:"box",font:{face:style.fontFamily,color:color("ink"),size:13},color:{background:color("surface-subtle"),border:color("line-strong"),highlight:{background:color("surface"),border:color("palette-green")}}},
      edges:{color:{color:color("ink-muted"),highlight:color("palette-green")}},physics:{stabilization:{iterations:90}},interaction:{hover:true}});
    const picker=el("select");picker.setAttribute("aria-label","Заметка графа");
    for(const v of data.nodes)picker.append(new Option(v.note.path||v.note.name,v.id));
    const selected=()=>data.nodes.find(v=>v.id===picker.value);
    const inbound=el("select");inbound.setAttribute("aria-label","Обратные ссылки");
    function links(){
      const matches=data.edges.filter(e=>e.to===picker.value).map(e=>data.nodes.find(n=>n.id===e.from));
      inbound.replaceChildren(new Option("Обратные ссылки · "+matches.length,""),...matches.map(n=>new Option(n.note.path||n.label,n.id)));graph.selectNodes([picker.value]);
    }
    picker.onchange=links;inbound.onchange=run(()=>{if(inbound.value)return open(data.nodes.find(n=>n.id===inbound.value).note);});
    graph.on("selectNode",e=>{picker.value=e.nodes[0];links();});graph.on("doubleClick",run(e=>{if(e.nodes.length)return open(data.nodes.find(n=>n.id===e.nodes[0]).note);}));
    tools.append(picker,button("Открыть заметку",()=>open(selected().note)),inbound);links();
  }
  const matches=(tab,s)=>tab.source?.owner===s.owner && tab.source?.kind===s.kind && tab.source?.path===s.path &&
    tab.source?.module===s.module && tab.source?.sheet===s.sheet && tab.source?.address===s.address;
  async function outline(n){
    const s=tabs.get(key(n))?.source||await snapshot(n);
    if(s.mime==="application/pdf"){
      await loadLibrary("pdf-lib");const pdf=await PDFLib.PDFDocument.load(bytes64(s.base64));
      return Array.from({length:pdf.getPageCount()},(_,i)=>({name:"Страница "+(i+1),page:i+1,revision:s.revision}));
    }
    return W.sections(s.text).map(h=>({name:h.title,section:String(h.start),revision:s.revision}));
  }
  async function openPart(n,item){
    await open(n);const t=tabs.get(key(n));if(t.source.revision!==item.revision)throw Error("Содержание изменилось. Раскройте дерево заново.");
    if(item.page)t.page=item.page;else {t.section=item.section;t.mode="markdown";}await show(t);
  }
  return {key,open,outline,openPart,wiki,empty,reset(){cleanup();active=null;tabs.clear();strip();},hasDirty:()=>[...tabs.values()].some(t=>t.dirty),
    beforeApply(s){if([...tabs.values()].some(t=>t.dirty && matches(t,s)))throw Error("Сначала сохраните или перечитайте черновик открытого документа.");},
    async refresh(turn){for(const t of tabs.values())if(!t.dirty && turn.sources.some(s=>turn.revisions[s.ref] && matches(t,s)))await reload(t,false);},
    suspend(){if(active && ["preview","original"].includes(active.mode))cleanup();graph?.stopSimulation();},
    async refreshEditor(){updateTitle();if(active && !area.childElementCount)await show(active);else editor?.refresh();},dispose:cleanup};
};
