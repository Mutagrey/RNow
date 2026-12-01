(() => {
  "use strict";
  const $=id=>document.getElementById(id), R=RNowReview;
  const call=(name,args={})=>RNPlugin.call("review."+name,args);
  const id=()=>crypto.randomUUID(), el=(tag,text)=>{const n=document.createElement(tag);if(text!==undefined)n.textContent=text;return n;};
  const box=$("dialog-body"),dlg=$("dialog"), io={preflight:(source,value,expected)=>call("preflight",{source,value,expected}),read:source=>call("read",{source}),write:(source,value,expected)=>call("write",{source,value,expected})};
  const roleLabels={composer:"Поле сообщения",send:"Отправка",assistant:"Текст ответа",user:"Текст сообщения пользователя",busy:"Индикатор генерации",done:"Метка готового ответа",thread:"Текущий диалог",new:"Новый диалог",select:"Ссылка в списке диалогов",model:"Выбор модели",upload:"Поле вложения",edit:"Редактирование запроса",editComposer:"Поле редактирования",editSubmit:"Сохранение исправленного запроса",stop:"Остановка"};
  const journal=RNowJournal.create({load:key=>call("load",{key}),save:(key,value,expected)=>call("save",{key,value,expected})});
  let draftTimer,textChanged=false;
  let nodes=[],project,chat,record,revision,library,connected="",boundPage="",profile={},profileRevision="missing",timer,epoch=0,busy=false,conflict=false;
  const live=new Set(), views=new Map(), selected=new Map();
  const key=(node,suffix)=>node.id+"."+suffix+".json";
  const digest=async value=>Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",new TextEncoder().encode(value))),b=>b.toString(16).padStart(2,"0")).join("");
  function say(s="",error=false){const t=dlg.open?$("dialog-error"):$("status");t.textContent=s;t.dataset.error=String(error);}
  async function work(fn){
    if(busy){say("Дождитесь завершения текущей операции.");return;}busy=true;document.body.setAttribute("aria-busy","true");
    try{await fn();}catch(e){say(e.message||String(e),true);}finally{busy=false;document.body.removeAttribute("aria-busy");}
  }
  const button=(label,fn,style)=>{const b=el("button",label);b.type="button";if(style)b.className=style;b.onclick=()=>work(fn);return b;};
  function dialog(title){$("dialog-title").textContent=title;box.replaceChildren();$("dialog-error").textContent="";if(!dlg.open)dlg.showModal();}
  $("dismiss").onclick=()=>{if(!busy)dlg.close();};
  dlg.addEventListener("cancel",e=>{if(busy)e.preventDefault();});
  function field(label,value="",type="input",options){
    const l=el("label",label),f=el(type);l.className="field";if(options)for(const [title,v] of options)f.append(new Option(title,v));
    if(type!=="select" || value)f.value=value;l.append(f);box.append(l);return f;
  }
  function check(label,checked=false,parent=box){const l=el("label"),c=el("input");l.className="check";c.type="checkbox";c.checked=checked;l.append(c,el("span",label));parent.append(l);return c;}
  function row(...children){const a=el("div");a.className="actions";a.append(...children);return a;}
  function details(label,value){const d=el("details");d.append(el("summary",label));d.ontoggle=()=>{if(d.open && !d.querySelector("pre"))d.append(el("pre",value));};return d;}
  function size64(s){return Math.floor(s.length*3/4)-(s.endsWith("==")?2:s.endsWith("=")?1:0);}
  function active(){return record?.turns.findLast(t=>["prepared","waiting","uncertain"].includes(t.status));}
  function stopPolling(){epoch++;clearTimeout(timer);}
  function blank(){return {schemaVersion:1,turns:[],draft:{text:"",sources:[],nextRef:1},url:RNPlugin.config.url||"",remote:null,
    instructions:RNPlugin.config.systemPrompt||"",skills:(RNPlugin.config.skills||[]).filter(s=>typeof s==="string").map(text=>({text,on:true}))};}
  async function save(){
    if(conflict)throw Error("История изменилась в другом окне. Переоткройте чат.");
    clearTimeout(draftTimer);textChanged=false;
    try{revision=await journal.save(key(chat,"chat"),record,revision);}
    catch(e){conflict=true;stopPolling();throw Error("Не удалось записать историю. Переоткройте чат для сверки. "+e.message);}
  }
  async function putNode(data){await call("save",{key:key(data,"node"),value:data,expected:"missing"});nodes.push(data);}
  async function loadChat(n){
    if(textChanged && record && !conflict)await save();
    stopPolling();boundPage="";connected="";profile={};profileRevision="missing";conflict=false;
    const rec=await journal.load(key(n,"chat"));
    if(rec && rec.value.schemaVersion!==1)throw Error("Неизвестная версия истории.");
    project=nodes.find(p=>p.id===n.parent);chat=n;record=rec?.value||blank();revision=rec?.revision||"missing";
    $("message").value=record.draft.text;render();say();
  }
  function tree(){
    const nav=$("tree");nav.replaceChildren();
    for(const p of nodes.filter(n=>n.kind==="project")){
      const b=button(p.name,async()=>{if(textChanged && !conflict)await save();stopPolling();project=p;chat=null;record=null;render();},"project");nav.append(b);
      for(const n of nodes.filter(n=>n.parent===p.id)){
        const c=button(n.name,()=>loadChat(n),"chat");c.setAttribute("aria-current",String(n.id===chat?.id));nav.append(c);
      }
      if(p.id===project?.id)nav.append(button("＋ Новый чат",newChat,"chat"));
    }
  }
  function newChat(){dialog("Новый чат");const name=field("Название");
    box.append(button("Создать чат",async()=>{if(!name.value.trim())throw Error("Введите название чата.");
      const n={schemaVersion:1,id:id(),kind:"chat",parent:project.id,name:name.value.trim(),created:Date.now()};
      await putNode(n);await loadChat(n);dlg.close();},"primary"));name.focus();}
  const optionsStudio=()=>library.projects.map(s=>[s,s]);
  function newProject(){
    dialog("Подключить проект");
    const kind=field("Источник","","select",[["Проект плагина Мастерской","studio"],["Книга Excel","workbook"],["Папка с файлами","folder"],["Текст и вложения вручную","manual"]]);
    const plugin=field("Проект Мастерской","","select",optionsStudio()),book=field("Имя открытой книги (пусто — активная)"),name=field("Название проекта");
    const write=check("Разрешить предлагаемые правки",true);
    const refresh=()=>{plugin.parentElement.hidden=kind.value!=="studio";book.parentElement.hidden=kind.value!=="workbook";write.parentElement.hidden=kind.value==="manual";};
    kind.onchange=refresh;refresh();
    box.append(button("Подключить",async()=>{
      let source=null;
      if(kind.value!=="manual")source=await call("attach",{kind:kind.value,name:kind.value==="studio"?plugin.value:book.value,write:write.checked});
      const title=name.value.trim()||source?.name;if(!title)throw Error("Введите название проекта.");
      const p={schemaVersion:1,id:id(),kind:"project",name:title,source,created:Date.now()};
      if(textChanged && !conflict)await save();await putNode(p);if(source)live.add(source.identity);stopPolling();project=p;chat=null;record=null;render();dlg.close();newChat();
    },"primary"));
  }
  async function reconnect(source){
    const info=await call("attach",{kind:source.kind,name:source.name,write:source.write});
    if(info.identity!==source.identity)throw Error("Выбран другой источник. Укажите первоначальную книгу, папку или проект.");
    live.add(info.identity);
  }
  async function ensureRoot(){if(project.source && !live.has(project.source.identity))await reconnect(project.source);}
  function add(sources){
    for(const s of sources){const duplicate=record.draft.sources.some(v=>v.owner && v.owner===s.owner && v.kind===s.kind && v.path===s.path && v.module===s.module && v.address===s.address && v.sheet===s.sheet);
      if(!duplicate)record.draft.sources.push({...s,ref:"T"+record.draft.nextRef++});}
  }
  async function acceptSources(sources){add(sources);record.draft.text=$("message").value;await save();dlg.close();render();say("Контекст добавлен.");}
  function instructions(){
    dialog("Инструкции для модели");const system=field("Системный промпт",record.instructions,"textarea");
    const skills=record.skills.map(s=>{const c=check(s.text,s.on);return {s,c};});
    const extra=field("Добавить навык или правило","","textarea");
    box.append(button("Сохранить",async()=>{record.instructions=system.value;record.skills=skills.map(({s,c})=>({...s,on:c.checked}));
      if(extra.value.trim())record.skills.push({text:extra.value.trim(),on:true});await save();dlg.close();},"primary"));
  }
  async function context(){
    library=await call("library");dialog("Добавить контекст");
    const options=[["Текст или выделенный фрагмент","text"],["Файл с компьютера","local"],["Исходники плагина","studio"],["Новый плагин для создания","plugin"],
      ["Как создавать плагины","guide"],["Возможности системы и инструменты","capabilities"],["Библиотека vendor","vendor"]];
    const source=project.source;
    if(source?.kind==="workbook")options.unshift(["Весь VBA-проект книги","vba"],["Диапазон ячеек","range"]);
    if(["folder","studio"].includes(source?.kind))options.unshift(["Исходники проекта целиком","project"],["Файл проекта","file"],["Новый файл в проекте","new"]);
    const type=field("Что добавить","","select",options),slot=el("div");box.append(slot);
    function form(){
      slot.replaceChildren();while(type.parentElement.nextElementSibling && type.parentElement.nextElementSibling!==slot)type.parentElement.nextElementSibling.remove();
      for(const n of [...box.children])if(n!==type.parentElement && n!==slot)n.remove();
      let name,area,path,sheet,address,mode,files,includeSource,allow;
      switch(type.value){
        case "text":name=field("Название фрагмента","Выделенный текст");area=field("Текст (Word, Outlook, PDF или свой источник)","","textarea");break;
        case "local":files=field("Выбрать файл");files.type="file";mode=field("Передать как","","select",[["Текст в сообщении","text"],["Исходный файл","original"]]);break;
        case "file":case "new":path=field("Относительный путь");if(type.value==="file" && source.kind==="folder")mode=field("Передать как","","select",[["Текст","text"],["Исходный файл","original"]]);break;
        case "vba":case "project":mode=field("Передать исходники как","","select",[["Текст в сообщении","text"],["Одно вложение с исходниками (.json)","bundle"]]);break;
        case "range":sheet=field("Лист");address=field("Адрес диапазона","A1");break;
        case "studio":name=field("Проект","","select",optionsStudio());allow=check("Разрешить правки этих файлов",false);break;
        case "vendor":name=field("Библиотека","","select",library.vendors.map(v=>[v.id+" "+v.version,v.id]));includeSource=check("Включить локальные исходники библиотеки");break;
        case "plugin":name=field("Имя будущего плагина");includeSource=check("Добавить инструкцию по созданию и возможности RNow",true);break;
      }
      box.append(button("Добавить",async()=>{
        const t=type.value;
        if(t==="text"){
          if(!area.value)throw Error("Вставьте текст.");return acceptSources([{name:name.value,kind:"reference",text:area.value}]);
        }
        if(t==="local"){
          const f=files.files[0];if(!f)throw Error("Выберите файл.");if(f.size>8*1024*1024)throw Error("Файл превышает 8 МиБ.");
          if(mode.value==="original"){
            const base64=await new Promise((done,fail)=>{const reader=new FileReader();reader.onerror=()=>fail(reader.error);reader.onload=()=>done(reader.result.split(",")[1]);reader.readAsDataURL(f);});
            return acceptSources([{kind:"reference",name:f.name,filename:f.name,mime:f.type||"application/octet-stream",mode:"original",base64}]);
          }
          const text=new TextDecoder("utf-8",{fatal:true,ignoreBOM:true}).decode(await f.arrayBuffer());
          if(text.includes("\0") || f.type==="application/pdf")throw Error("Выберите исходный файл или вставьте выделенный текст.");
          return acceptSources([{kind:"reference",name:f.name,text}]);
        }
        let owner=source?.identity,attachment;
        if(t==="studio"){attachment=await call("attach",{kind:"studio",name:name.value,write:allow.checked});owner=attachment.identity;live.add(owner);}
        else if(["vba","range","project","file","new"].includes(t))await ensureRoot();
        const got=await call("capture",{type:t==="studio"?"project":t,owner,path:path?.value,sheet:sheet?.value,address:address?.value,
          name:name?.value,includeSource:includeSource?.checked,mode:mode?.value});
        if(mode?.value==="bundle"){
          const group=id(),filename=project.name.replace(/[<>:"/\\|?*]/g,"_")+"-sources.json";
          for(const s of got)Object.assign(s,{mode:"bundle",filename,group});
        }
        if(t==="plugin" && includeSource.checked){
          for(const type of ["guide","capabilities"]){const [ref]=await call("capture",{type});if(!record.draft.sources.some(s=>s.name===ref.name))got.push(ref);}
        }
        if(attachment)for(const s of got)s.connection=attachment;
        await acceptSources(got);
      },"primary"));
    }
    type.onchange=form;form();
  }
  function chips(){
    const c=$("chips");c.replaceChildren();
    for(const s of record.draft.sources){
      const b=button(s.ref+" · "+s.name+" ×",async()=>{record.draft.sources=record.draft.sources.filter(v=>v.ref!==s.ref);await save();chips();},"pill");
      b.title="Убрать из следующего сообщения";c.append(b);
    }
  }
  const site=(op,value="",session="")=>call("site",{op,value,session});
  async function configure(url){
    await call("open",{url});connected=url;const rec=await call("profile",{url});profile=rec?.value||{};profileRevision=rec?.revision||"missing";
    await site("profile",JSON.stringify(profile));
  }
  async function settings(){
    dialog("Внешний сайт");
    const url=field("Полный URL",record.remote?.url || record.url),open=button("Открыть сайт",async()=>{
      const target=new URL(url.value).href;
      await call("open",{url:target});connected=target;if(record.url!==target && record.remote?.url!==target){record.remote=null;boundPage="";}record.url=target;await save();
      // Opening WebView2 is asynchronous. Login and navigation are performed in the other window.
      const rec=await call("profile",{url:target});profile=rec?.value||{};profileRevision=rec?.revision||"missing";
      say("Окно открыто. Войдите на сайте и выберите диалог.");
    });
    box.append(open);
    const unique=check("URL однозначно указывает на этот диалог (если на сайте нет метки текущего диалога)",!!record.remote?.unique);
    const role=field("Элемент сайта","","select",Object.entries(roleLabels).map(([v,t])=>[t,v]));
    const css=field("CSS-селектор (можно уточнить вручную)",profile[role.value]||"");
    role.onchange=()=>{css.value=profile[role.value]||"";};
    async function setSelector(value){
      const next={...profile};if(value)next[role.value]=value;else delete next[role.value];
      await site("profile",JSON.stringify(next));const rev=await call("profile",{url:connected,profile:next,expected:profileRevision});
      profile=next;profileRevision=rev;css.value=value;boundPage="";say("Сопоставление сохранено.");
    }
    box.append(row(button("Указать на сайте",async()=>{await site("pick",role.value);say("Щёлкните по элементу в окне сайта, затем нажмите «Получить выбор».");}),
      button("Получить выбор",async()=>{const r=await site("picked");if(r.selection?.role!==role.value)throw Error("Элемент ещё не выбран.");
        await setSelector(r.selection.selector);}),button("Сохранить селектор",()=>setSelector(css.value.trim()))));
    box.append(button("Привязать открытый диалог",async()=>{
      if(!connected)await configure(record.url);else await site("profile",JSON.stringify(profile));
      const s=await site("state");if(!s.ready || !profile.assistant)throw Error("Сопоставьте поле сообщения, кнопку отправки и текст ответа.");
      if(!s.threadMapped && !unique.checked)throw Error("Укажите метку текущего диалога или подтвердите его уникальный URL.");
      const take=async()=>{record.remote={session:s.session,url:s.url,unique:unique.checked};boundPage=s.page;await save();dlg.close();render();say("Внешний диалог привязан.");};
      if(record.remote && record.remote.session!==s.session){dialog("Сменить внешний диалог");box.append(el("p",record.remote.url+" → "+s.url),button("Подтвердить новый диалог",take));}
      else await take();
    },"primary"));
    box.append(button("Управление диалогами сайта",async()=>{
      const s=await site("state");dialog("Диалоги сайта");
      if(profile.new)box.append(button("Новый диалог на сайте",async()=>{await site("new");boundPage="";dlg.close();say("Привяжите новый диалог.");}));
      for(const n of s.sessions)box.append(button(n,async()=>{await site("select",n);boundPage="";dlg.close();say("Привяжите выбранный диалог.");}));
      if(s.models.length){const model=field("Модель","","select",s.models.map(v=>[v,v]));box.append(button("Выбрать модель",()=>site("model",model.value,s.session)));}
      if(profile.stop)box.append(button("Остановить ответ на сайте",()=>site("stop","",s.session)));
    }));
  }
  async function checkRemote(){
    if(!connected || !boundPage || !record.remote)throw Error("Откройте «Внешний сайт» и привяжите нужный диалог.");
    const s=await site("state","",record.remote.session);
    if(s.page!==boundPage || !s.ready)throw Error("Страница изменилась. Подтвердите диалог снова.");return s;
  }
  function preview(){
    if(active())throw Error("Сначала получите ответ или завершите ожидание предыдущего сообщения.");
    const message=$("message").value,sources=structuredClone(record.draft.sources),skills=record.skills.filter(s=>s.on).map(s=>s.text);
    const prompt=R.compose(message,sources,[...RNPlugin.rules,record.instructions].filter(Boolean).join("\n"),skills);
    const replaced=record.draft.editing && record.turns.find(t=>t.id===record.draft.editing);
    dialog("Проверить отправку");if(replaced)box.append(el("p","На сайте будет отредактирован последний запрос."));
    box.append(el("p",record.remote?.url || "Внешний диалог ещё не привязан"),el("pre",prompt));
    const originals=R.attachments(sources);
    let checked;
    if(originals.length){
      box.append(el("h3","Вложения на сайте"));
      for(const f of originals){box.append(el("p",f.filename+" · "+size64(f.base64)+" байт"));if(f.plain)box.append(details("Содержимое вложения",f.plain));}
      if(profile.upload)box.append(button("Передать вложения на сайт",async()=>{const s=await checkRemote();
        await call("upload",{files:originals.map(({filename,mime,base64})=>({filename,mime,base64})),session:s.session});say("Проверьте имена в окне сайта.");}));
      box.append(el("p","При необходимости прикрепите оригиналы через кнопку самого сайта."));
      checked=check("Проверил имена всех вложений в окне сайта");
    }
    box.append(button("Отправить один раз",async()=>{
      if(checked && !checked.checked)throw Error("Сначала проверьте вложения.");
      const s=await checkRemote();if(s.busy)throw Error("На сайте ещё формируется ответ.");
      if(replaced && (!replaced.run || s.latestRun!==replaced.run || s.session!==replaced.session))throw Error("Последний запрос на сайте изменился. Подготовьте обычное уточнение.");
      const turn={id:id(),...(replaced && {replaces:replaced.id}),time:new Date().toISOString(),message,prompt,sources,instructions:record.instructions,skills,session:s.session,status:"prepared",receipts:{},revisions:{},answers:{}};
      if(record.draft.origin && record.draft.promptHash===await digest(prompt))turn.origin=record.draft.origin;
      record.turns.push(turn);record.draft={text:"",sources:[],nextRef:1};$("message").value="";await save();
      dlg.close();render();
      try{const receipt=await call("submit",{prompt,session:s.session,replaceRun:replaced?.run});turn.run=receipt.run;turn.status="waiting";await save();render();poll(turn);}
      catch(e){turn.status="uncertain";await save();render();throw Error("Проверьте отправку на сайте. "+e.message);}
    },"primary"));
  }
  async function captureReply(t,manual){
    const s=await checkRemote();if(t.session!==s.session&&!manual)throw Error("Внешний диалог изменился.");
    const reply=await call("reply",{session:s.session,manual});Object.assign(t,reply);t.status="answered";t.replySession=s.session;await save();stopPolling();render();say("Ответ сохранён.");
  }
  function poll(t){
    stopPolling();const generation=epoch,started=Date.now();
    const next=async()=>{if(generation!==epoch || active()?.id!==t.id)return;
      if(busy){timer=setTimeout(next,500);return;}
      try{const s=await checkRemote();if(generation!==epoch)return;
        if(busy){timer=setTimeout(next,500);return;}
        if(s.complete){await work(()=>captureReply(t,false));return;}
        if(Date.now()-started>180000 || (!profile.busy && !profile.done)){
          say("Когда ответ будет готов, нажмите «Забрать ответ с сайта».");return;
        }
        timer=setTimeout(next,700);
      }catch(e){if(generation===epoch)say(e.message,true);}
    };timer=setTimeout(next,300);
  }
  function manual(t){
    dialog("Забрать последний ответ");box.append(el("p","Убедитесь, что открыт нужный диалог и генерация завершилась."),
      button("Сохранить ответ",async()=>{await captureReply(t,true);dlg.close();},"primary"));
  }
  async function restoreTargets(t,actions){
    for(const ref of new Set(actions.map(a=>a.target))){
      const s=t.sources.find(x=>x.ref===ref);
      if(s.kind==="plugin" || s.kind==="vba" || !live.has(s.owner)){
        if(s.owner && !live.has(s.owner)){const spec=s.connection||project.source;if(!spec||spec.identity!==s.owner)throw Error("Нет описания привязки.");await reconnect(spec);}
        await call("authorize",{source:s});
      }
    }
  }
  function cellName(address,row,column){
    const m=/^\$?([A-Z]+)\$?(\d+)/i.exec(address);if(!m)return "["+(row+1)+","+(column+1)+"]";
    let col=[...m[1].toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)+column,letters="";
    while(col>0){col--;letters=String.fromCharCode(65+col%26)+letters;col=Math.floor(col/26);}
    return letters+(Number(m[2])+row);
  }
  function changes(s,a,card){
    const value=R.result(s,[a]);
    if(a.kind==="cells"){
      for(let r=0;r<value.length;r++)for(let c=0;c<value[r].length;c++)if(value[r][c]!==s.values[r][c])
        card.append(el("pre",cellName(s.address,r,c)+"  "+JSON.stringify(s.values[r][c])+" → "+JSON.stringify(value[r][c])));
    }else{
      const pairs=a.kind==="plugin.create"?Object.entries(value).map(([path,v])=>[path,"",v]):[[s.name,s.text||"",value]];
      for(const [path,before,after] of pairs){const d=el("div");d.className="diff";if(a.kind==="plugin.create")card.append(el("strong",path));
        const diff=RNowTextDiff.format(before,after);RNowTextDiff.render(d,diff);card.append(d);
        if(!diff.complete||diff.truncated)card.append(details("Полный исходный текст",before),details("Полный результат",after));
      }
    }
  }
  function renderTurn(t){
    const entry=el("article");entry.className="entry";entry.dataset.turn=t.id;
    const sent=el("p",t.message);sent.className="outgoing";entry.append(sent,details("Отправленный контекст · "+t.sources.length,t.prompt));
    if(t.status!=="answered"){
      if(t.status==="closed"){entry.append(el("small","Ожидание завершено пользователем."));return entry;}
      entry.append(row(el("span",t.status==="waiting"?"Ожидание ответа":"Проверьте отправку на сайте"),button("Забрать ответ с сайта",()=>manual(t)),
        button("Завершить ожидание",()=>{dialog("Завершить ожидание");box.append(el("p","Отправка останется в истории."),button("Завершить",async()=>{stopPolling();t.status="closed";await save();dlg.close();render();}));})));return entry;
    }
    const parsed=views.get(t.id)!=="raw",body=el("section");
    const tab=(title,val)=>{const b=button(title,()=>{views.set(t.id,val);render();},"tab");b.setAttribute("aria-pressed",String(parsed===(val==="review")));return b;};
    entry.append(row(tab("Предложения","review"),tab("Исходный ответ","raw")),body);
    if(t.origin)entry.append(button("Открыть ответ в мастерской",()=>call("returnReply",{origin:t.origin,prompt:t.prompt,raw:t.raw,formatted:t.formatted,edited:t.edited})));
    if(!parsed){body.append(el("pre",t.raw));return entry;}
    let review;
    try{review=R.parse(t.edited??t.formatted??t.raw,t.sources);}catch(e){
      body.append(el("p","Не удалось разобрать ответ. "+e.message),row(button("Исправить копию",()=>{
        dialog("Локальная копия ответа");const f=field("Текст для повторного разбора",t.edited??t.raw,"textarea");
        box.append(button("Разобрать копию",async()=>{R.parse(f.value,t.sources);t.edited=f.value;await save();dlg.close();render();}));
      }),button("Подготовить уточнение",async()=>{delete record.draft.editing;record.draft.text="Исправьте формат предыдущего ответа. "+e.message;$("message").value=record.draft.text;await save();$("message").focus();}),
      ...(profile.edit?[button("Редактировать последний запрос",async()=>{
        const s=await checkRemote();
        if(t!==record.turns.at(-1)||!t.run||s.latestRun!==t.run||t.session!==s.session)throw Error("Последний запрос изменился. Подготовьте уточнение.");
        record.draft={editing:t.id,text:t.message+"\n\nИсправьте формат ответа. "+e.message,sources:structuredClone(t.sources),
          nextRef:1+Math.max(0,...t.sources.map(item=>Number(item.ref.slice(1))))};
        $("message").value=record.draft.text;await save();render();$("message").focus();
      })]:[])));return entry;
    }
    if(t.edited!==undefined)body.append(el("small","Разобрана исправленная локальная копия."));
    if(review.prose)body.append(el("pre",review.prose));
    const selections=selected.get(t.id)||new Set();selected.set(t.id,selections);
    const apply=async actions=>{await restoreTargets(t,actions);try{await R.apply(t,actions.map(a=>a.id),io,save);}finally{render();}};
    for(const a of review.actions){
      const s=t.sources.find(v=>v.ref===a.target),card=el("div");card.className="card";card.dataset.action=a.id;
      const state=t.receipts[a.id]?.state||"pending",labels={applied:"Применено",pending:"Предложено",writing:"Требует сверки",unknown:"Результат неизвестен",rejected:"Отклонено при записи"};
      const c=check(a.label,selections.has(a.id),card);c.disabled=!!t.origin || state==="applied";c.onchange=()=>c.checked?selections.add(a.id):selections.delete(a.id);
      card.append(el("small",s.name+" · "+labels[state]));changes(s,a,card);
      if(["unknown","writing"].includes(state))card.append(button("Сверить с источником",async()=>{await restoreTargets(t,[a]);await R.reconcile(t,s.ref,io,save);render();}));
      else if(!t.origin && state!=="applied")card.append(button("Применить",()=>apply([a])));
      body.append(card);
    }
    if(!t.origin && review.actions.length>1)body.append(row(button("Применить выбранные",()=>apply(review.actions.filter(a=>selections.has(a.id)))),button("Применить все",()=>apply(review.actions))));
    if(review.questions.length){
      const form=el("section"),getters=[];form.className="card";form.append(el("h3","Уточнения"));
      for(const q of review.questions){
        const group=el("div");group.className="question";group.append(el("strong",q.label));form.append(group);
        if(q.kind==="text"){const f=el("textarea");f.setAttribute("aria-label",q.label);f.value=t.answers[q.id]||"";group.append(f);getters.push(()=>[q,f.value]);}
        else {const inputs=q.options.map(v=>{const c=check(v,(Array.isArray(t.answers[q.id])?t.answers[q.id]:[t.answers[q.id]]).includes(v),group);
          if(q.kind==="single"){c.type="radio";c.name=t.id+q.id;}return c;});
          getters.push(()=>[q,q.kind==="single"?q.options[inputs.findIndex(c=>c.checked)]:q.options.filter((_,i)=>inputs[i].checked)]);}
      }
      form.append(button("Добавить ответы в следующее сообщение",async()=>{const lines=[];
        for(const get of getters){const [q,v]=get();if(v?.length){t.answers[q.id]=v;lines.push(q.label+" — "+(Array.isArray(v)?v.join(", "):v));}}
        if(!lines.length)throw Error("Ответьте хотя бы на один вопрос.");record.draft.text=[$("message").value,...lines].filter(Boolean).join("\n");$("message").value=record.draft.text;await save();$("message").focus();}));
      body.append(form);
    }
    return entry;
  }
  function render(){
    tree();$("project-name").textContent=project?.name||"";$("title").textContent=chat?.name||"Веб-чат";
    $("site-settings").hidden=!chat;$("compose").hidden=!chat;const feed=$("feed");feed.replaceChildren();
    if(!chat){feed.append(el("p",project?"Создайте или выберите чат проекта.":"Подключите книгу, папку или проект плагина."),button(project?"Создать чат":"Подключить проект",project?newChat:newProject));return;}
    if(!record.turns.length)feed.append(el("p","Добавьте контекст, затем проверьте сообщение перед отправкой."));
    for(const t of record.turns)feed.append(renderTurn(t));chips();
  }
  $("project-add").onclick=()=>work(async()=>{library=await call("library");newProject();});
  $("site-settings").onclick=()=>work(settings);$("context").onclick=()=>work(context);$("instructions").onclick=()=>work(instructions);$("preview").onclick=()=>work(preview);
  $("message").oninput=()=>{
    if(!record)return;record.draft.text=$("message").value;textChanged=true;clearTimeout(draftTimer);
    const flush=()=>{if(!record||!textChanged||conflict)return;if(busy){draftTimer=setTimeout(flush,600);return;}work(save);};
    draftTimer=setTimeout(flush,600);
  };
  async function importRequest(draft) {
    // A separate draft preserves any existing conversation and its unsent message.
    const group=nodes.find(n=>n.kind==="project" && n.workspace===draft.workspace) ||
      {schemaVersion:1,id:id(),kind:"project",name:draft.workspace,workspace:draft.workspace,source:null,created:Date.now()};
    if(!nodes.includes(group))await putNode(group);
    const n={schemaVersion:1,id:id(),kind:"chat",parent:group.id,name:draft.message.slice(0,72),created:Date.now()};
    await putNode(n);await loadChat(n);
    record.draft={text:draft.message,sources:draft.sources,nextRef:1+Math.max(0,...draft.sources.map(s=>Number(s.ref.slice(1)))),
      origin:draft.origin,promptHash:await digest(R.compose(draft.message,draft.sources,draft.instructions,draft.skills))};
    record.instructions=draft.instructions;record.skills=draft.skills.map(text=>({text,on:true}));
    $("message").value=draft.message;await save();render();say("Запрос из мастерской готов к проверке.");
  }
  work(async()=>{library=await call("library");nodes=(await call("nodes")).sort((a,b)=>a.created-b.created);
    const draft=await call("incoming");if(draft){await importRequest(draft);return;}
    const last=nodes.filter(n=>n.kind==="chat").at(-1);if(last)await loadChat(last);else{project=nodes.find(n=>n.kind==="project");render();}});
})();
