// Local source access shared by the workspace and the isolated review plugin.
"use strict";
window.RNowSources = (() => {
  const encoder=new TextEncoder(), uid=()=>crypto.randomUUID();
  const message=(code,text)=>Object.assign(Error(text),{code});
  const missing=()=>({revision:"missing",value:""});
  const sha=async bytes=>[...new Uint8Array(await crypto.subtle.digest("SHA-256",bytes))].map(x=>x.toString(16).padStart(2,"0")).join("");
  const bytes64=bytes=>{const parts=[];for(let i=0;i<bytes.length;i+=16384)parts.push(String.fromCharCode(...bytes.subarray(i,i+16384)));return btoa(parts.join(""));};
  function decode(bytes) {
    let encoding="utf-8";
    if(bytes[0]===255 && bytes[1]===254)encoding="utf-16le";
    else if(bytes[0]===254 && bytes[1]===255)encoding="utf-16be";
    const read=codec=>new TextDecoder(codec,{fatal:true,ignoreBOM:true}).decode(bytes);
    let text;
    try{text=read(encoding);}catch{encoding="windows-1251";text=read(encoding);}
    if(text.includes("\0"))throw Error("Двоичный файл. Выберите «Оригинал» или вставьте выделенный текст.");
    return {text,encoding};
  }
  function encode(text,codec) {
    if(!codec || codec==="utf-8")return encoder.encode(text);
    if(codec==="windows-1251"){
      const alphabet=new Map(Array.from({length:256},(_,i)=>[new TextDecoder(codec).decode(Uint8Array.of(i)),i]));
      return Uint8Array.from([...text],c=>{if(!alphabet.has(c))throw message("INVALID_PARAMS","Символ не представим в Windows-1251.");return alphabet.get(c);});
    }
    const bytes=new Uint8Array(text.length*2),view=new DataView(bytes.buffer);
    for(let i=0;i<text.length;i++)view.setUint16(i*2,text.charCodeAt(i),codec==="utf-16le");
    return bytes;
  }
  const pathName=p=>{RNowProject.path(p);if(p.split("/").some(v=>/^(?:CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])(?:\.|$)/i.test(v)))throw Error("Имя зарезервировано.");return p;};
  function create({client,resources,host,shelf,backends,vendor,libraries,versions,catalog,text,signal,permissions:requested,changed,guide}) {
    const handles=client?null:RNowProject.openBrowserStore("rnow.review.handles");
    const roots=new Map(),vbaSnapshots=new Map(),grantedProjects=new Set(),permissions=new Set(requested);
    function grant(permission){if(!permissions.has(permission))throw message("ACCESS_DENIED","Право отсутствует: "+permission);}
    const localStore=name=>backends.get(name)||shelf;
    async function attach({kind,name,write}) {
      if(kind==="studio"){
        grant("draft.read"); if(write)grant("draft.edit");
        if(!await localStore(name).load(name))throw Error("Проект не найден.");
        const info={identity:"studio:"+name,kind,name,write:!!write};roots.set(info.identity,{info});return info;
      }
      const domain=kind==="workbook"?"excel":"files";grant(domain+".read");if(write)grant(domain+".write");
      let info,handle;
      if(client){
        info=await resources.attach(kind,write?"write":"read",name);
        if(!info.identity){await resources.detach(info.id);throw Error("Обновите native-хост для устойчивой привязки.");}
      }else{
        const mode=write?"readwrite":"read";
        if(kind==="folder" && window.showDirectoryPicker)handle=await window.showDirectoryPicker({mode});
        else if(kind==="file" && window.showOpenFilePicker)[handle]=await window.showOpenFilePicker({multiple:false});
        else throw Error("Для книги нужен Excel. Папки и файлы доступны в Chrome на localhost.");
        if(write && await handle.requestPermission({mode})!=="granted")throw message("ACCESS_DENIED","Нет разрешения на запись.");
        let identity;
        for(const id of await handles.list()){if(await (await handles.load(id)).value.isSameEntry(handle)){identity=id;break;}}
        if(!identity){identity=uid();await handles.save(identity,handle,"missing");}
        info={kind,name:handle.name,identity,write:!!write};
      }
      if(signal.aborted){if(info.id)await resources.detach(info.id);signal.throwIfAborted();}
      const prev=roots.get(info.identity);if(prev?.id && !prev.borrowed)await resources.detach(prev.id);
      const {id,...publicInfo}=info;roots.set(info.identity,{info:publicInfo,id,handle});return publicInfo;
    }
    function root(identity,write=false) {
      const r=roots.get(identity);
      if(!r)throw message("CLOSED","Подключите исходный документ или проект снова.");
      if(write&&!r.info.write)throw message("WRITE_DISABLED","Подключите источник с доступом на запись.");
      return r;
    }
    async function modules(r,readSignal=signal) {
      grant("vba.read");
      r.modules=(await client.request("vba.modules",{binding:r.id},{signal:readSignal})).items;
      return r.modules;
    }
    async function directory(handle,path) {
      let dir=handle;for(const part of path.split("/").filter(Boolean))dir=await dir.getDirectoryHandle(part);return dir;
    }
    async function files(r,path=""){
      if(path)pathName(path);
      if(r.id)return (await resources.list({binding:r.id,path})).items;
      const out=[];for await(const entry of (await directory(r.handle,path)).values())out.push({name:entry.name,kind:entry.kind==="directory"?"folder":"file"});
      return out;
    }
    async function contents(r,path,readSignal=signal){
      if(r.info.kind==="folder")pathName(path);
      if(r.id){
        const stream=await resources.readStream({binding:r.id,path},{signal:readSignal});
        try{
          if(stream.size>8*1024*1024)throw Error("Файл больше 8 МиБ. Выберите фрагмент текста или прикрепите вручную на сайте.");
          const bytes=new Uint8Array(stream.size);let offset=0;for await(const part of stream){bytes.set(part,offset);offset+=part.length;}
          return {bytes,revision:stream.revision};
        }finally{await stream.close();}
      }
      const f=await (await fileHandle(r,path)).getFile();
      if(f.size>8*1024*1024)throw Error("Файл больше 8 МиБ.");
      const bytes=new Uint8Array(await f.arrayBuffer());return {bytes,revision:await sha(bytes)};
    }
    async function fileHandle(r,path,create=false) {
      if(r.info.kind==="file")return r.handle;
      const parts=pathName(path).split("/"),leaf=parts.pop();
      return (await directory(r.handle,parts.join("/"))).getFileHandle(leaf,{create});
    }
    async function pluginRecord(name){
      const rec=await localStore(name).load(name);
      return rec && {value:rec.value.draft,revision:rec.revision};
    }
    async function read(s,readSignal=signal){
      readSignal.throwIfAborted();
      if(s.kind==="plugin"){
        grant("draft.edit");if(!grantedProjects.has(s.name))throw Error("Снова выберите цель для черновика «"+s.name+"».");
        return (await pluginRecord(s.name)) || missing();
      }
      const r=root(s.owner);
      if(r.info.kind==="studio"){
        const rec=await pluginRecord(r.info.name);if(!rec)throw Error("Проект закрыт.");
        const v=rec.value[pathName(s.path)];if(typeof v!=="string")return missing();
        return {revision:await sha(encoder.encode(v)),value:v};
      }
      if(s.kind==="vba"){
        grant("vba.read");const target={binding:r.id,module:s.module},parts=[];
        let offset=0,revision,size;
        do{
          const v=await client.request("vba.read",{...target,offset,...(revision && {expectedRevision:revision})},{signal:readSignal});
          if(!Number.isSafeInteger(v.size)||v.size<0||v.size>4194304||typeof v.text!=="string"||typeof v.revision!=="string"||
             (revision && (revision!==v.revision||size!==v.size))||offset+v.text.length>v.size||(!v.text && offset<v.size))throw Error("Неполный снимок VBA.");
          revision=v.revision;size=v.size;parts.push(v.text);offset+=v.text.length;
        }while(offset<size);
        const rec={value:parts.join(""),revision};vbaSnapshots.set(JSON.stringify(target),rec);return rec;
      }
      if(s.kind==="range"){const v=await resources.read({binding:r.id,kind:"range",sheet:s.sheet,address:s.address},{signal:readSignal});return {value:v.values,revision:v.revision};}
      try{const v=await contents(r,s.path,readSignal);return {value:decode(v.bytes).text,revision:v.revision};}
      catch(e){if(s.kind==="new" && (e.code==="NOT_FOUND" || e.name==="NotFoundError"))return missing();throw e;}
    }
    function checkRevision(actual,expected){if(actual!==expected)throw message("CONFLICT","Цель изменилась после снимка.");}
    async function write({source:s,value,expected},checkOnly=false){
      if(s.kind==="plugin"){
        grant("draft.edit");if(!grantedProjects.has(s.name)||expected!=="missing" || backends.has(s.name))throw message("CONFLICT","Цель создания занята или закрыта.");
        const m=RNowProject.manifest(value,versions);if(m.name!==s.name)throw message("INVALID_PARAMS","Имя проекта изменено.");
        if(checkOnly){if(await pluginRecord(s.name))throw message("CONFLICT","Имя проекта занято.");return true;}
        const project=RNowProject.fresh(s.name);project.draft=value;
        const revision=await shelf.save(s.name,project,"missing");await changed();return {revision};
      }
      const r=root(s.owner,true);
      if(r.info.kind==="studio"){
        grant("draft.edit");const store=localStore(r.info.name),rec=await store.load(r.info.name),p=pathName(s.path);
        const old=rec.value.draft[p];checkRevision(typeof old==="string"?await sha(encoder.encode(old)):"missing",expected);
        rec.value.draft[p]=value;RNowProject.verify(rec.value);
        if(checkOnly)return true;
        await store.save(r.info.name,rec.value,rec.revision);await changed();return {revision:await sha(encoder.encode(value))};
      }
      if(s.kind==="vba"){
        grant("vba.write");const target={binding:r.id,module:s.module},old=vbaSnapshots.get(JSON.stringify(target));
        if(old?.revision!==expected)throw message("CONFLICT","Перечитайте исходный модуль.");
        let start=0,end=0;const before=old.value;
        while(start<before.length && start<value.length && before[start]===value[start])start++;
        while(end<before.length-start && end<value.length-start && before[before.length-end-1]===value[value.length-end-1])end++;
        const text=value.slice(start,value.length-end);
        if(text.length>131072)throw message("INVALID_PARAMS","Вставка больше 128 Ки символов. Разделите правки или используйте экспорт.");
        return client.request(checkOnly?"vba.checkWrite":"vba.write",{...target,start,count:before.length-start-end,text,expectedRevision:expected},{signal});
      }
      if(s.kind==="range"){grant("excel.write");
        if(checkOnly)return client.request("excel.checkRangeWrite",{binding:r.id,sheet:s.sheet,address:s.address,values:value,expectedRevision:expected},{signal});
        return resources.write({binding:r.id,kind:"range",sheet:s.sheet,address:s.address},value,expected,{signal});}
      grant("files.write");const bytes=encode(value,s.encoding);
      if(checkOnly){
        if(r.id)return resources.checkWrite({binding:r.id,path:s.path},bytes.length,expected,{signal});
        if(await r.handle.queryPermission({mode:"readwrite"})!=="granted")throw message("ACCESS_DENIED","Нет права записи в эту папку.");
        return true;
      }
      if(r.id)return resources.write({binding:r.id,path:s.path},bytes,expected,{signal});
      return navigator.locks.request("rnow-review/"+s.owner+"/"+s.path, async()=>{
        const cur=await read(s);checkRevision(cur.revision,expected);
        const f=await fileHandle(r,s.path,expected==="missing"),w=await f.createWritable();
        try{await w.write(bytes);await w.close();}catch(e){await w.abort().catch(()=>{});throw e;}
        return {revision:await sha(bytes)};
      });
    }
    async function capture(a,readSignal=signal) {
      readSignal.throwIfAborted();
      if(a.type==="guide"){
        const spec=JSON.parse(await text("core/platform-capabilities.json")).pluginManifest;
        const example=RNowProject.fresh("Мой плагин","my.notes").draft;
        return [{kind:"reference",name:"Как создать плагин RNow",text:[guide,"JSON-схема plugin.json",JSON.stringify(spec,null,2),
          "Рабочий минимальный проект",JSON.stringify(example,null,2)].join("\n\n")}];
      }
      if(a.type==="capabilities"){
        const {hosts,bridge}=JSON.parse(await text("core/platform-capabilities.json"));
        return [{kind:"reference",name:"Возможности RNow",text:JSON.stringify({
        environment:client?"Excel":"Браузер",bridgeVersion:host?.protocolVersion||null,available:host?.capabilities||{},
        platform:{hosts,bridge},nativeCommands:host?.commands||[],pluginTools:catalog.tools,installedLibraries:versions,
        note:"Каталог описывает платформу. Доступ конкретного плагина определяют manifest, RNPlugin.describe(), выбранный ресурс и native-хост."
      },null,2)}];}
      if(a.type==="vendor"){
        const pkg=vendor.packages.find(p=>p.id===a.name);if(!pkg)throw Error("Библиотека не найдена.");
        const ref={kind:"reference",name:pkg.id+"@"+pkg.version,text:JSON.stringify(pkg,null,2)};
        if(!a.includeSource)return [ref];
        const out=[ref];for(const f of pkg.files)out.push({kind:"reference",name:f.path,text:await text(f.path)});return out;
      }
      if(a.type==="library"){
        const pkg=libraries?.packages.find(p=>p.id===a.name && p.version===a.version);
        if(!pkg)throw Error("Версия библиотеки не найдена.");
        const name=pkg.id+"@"+pkg.version;
        const descriptor={id:pkg.id,version:pkg.version,dependencies:pkg.dependencies||{},files:pkg.files.map(f=>f.path)};
        const out=[{kind:"reference",name,text:JSON.stringify(descriptor,null,2)}];
        if(a.includeSource)for(const f of pkg.files)out.push({kind:"reference",name:name+" / "+f.path,text:pkg.local?f.source:await text(f.path)});
        return out;
      }
      if(a.type==="plugin"){
        grant("draft.edit");if(!a.name?.trim()||a.name.length>120)throw Error("Введите название нового плагина.");
        if(await pluginRecord(a.name))throw message("CONFLICT","Это имя уже занято.");
        grantedProjects.add(a.name);return [{kind:"plugin",name:a.name,revision:"missing",writable:true,versions}];
      }
      const r=root(a.owner),base={owner:a.owner,writable:r.info.write};
      if(a.type==="vba"){
        const items=a.module && r.modules?.some(m=>m.name===a.module)?r.modules:await modules(r,readSignal);
        const selected=a.module?items.filter(m=>m.name===a.module):items;
        if(a.module && !selected.length)throw Error("Модуль отсутствует в закреплённой книге.");
        const out=[];for(const m of selected){const s={...base,kind:"vba",module:m.name,componentType:m.type,name:r.info.name+" / "+m.name,writable:base.writable && permissions.has("vba.write") && !!host.capabilities.vbaWrite};const rec=await read(s,readSignal);out.push({...s,text:rec.value,revision:rec.revision});}return out;
      }
      if(a.type==="range"){
        const s={...base,kind:"range",sheet:a.sheet,address:a.address,name:a.sheet+"!"+a.address};
        const v=await read(s);return [{...s,values:v.value,revision:v.revision}];
      }
      if(a.type==="new"){
        const s={...base,path:pathName(a.path),kind:"new",name:a.path};if(!base.writable)throw Error("Требуется право на запись.");
        checkRevision((await read(s)).revision,"missing");return [{...s,revision:"missing"}];
      }
      let paths=[r.info.kind==="file"?"":a.path];
      if(a.type==="project") {
        if(r.info.kind==="studio")paths=Object.keys((await pluginRecord(r.info.name)).value);
        else{
          paths=[];async function walk(dir,depth){if(depth>12)throw Error("Слишком глубокое дерево исходников.");
            for(const e of await files(r,dir)){const p=dir?dir+"/"+e.name:e.name;if(e.kind==="folder")await walk(p,depth+1);else if(/\.(bas|cls|frm)$/i.test(p))paths.push(p);
              if(paths.length>256)throw Error("Больше 256 модулей. Выберите отдельные файлы.");}}
          await walk("",0);
        }
      }
      const out=[];
      for(const path of paths.sort()){
        const s={...base,kind:"file",path,name:path || r.info.name};
        if(r.info.kind==="studio"){const v=await read(s);out.push({...s,text:v.value,revision:v.revision});continue;}
        const v=await contents(r,path,readSignal);
        if(a.mode==="original")out.push({...s,mode:"original",writable:false,revision:v.revision,filename:s.name.split("/").at(-1),mime:/\.pdf$/i.test(s.name)?"application/pdf":RNowFormats.imageType(v.bytes)||"application/octet-stream",base64:bytes64(v.bytes)});
        else {
          if(/\.pdf$/i.test(s.name))throw Error("Для PDF выберите оригинал или вставьте выделенный текст.");
          out.push({...s,...decode(v.bytes),revision:v.revision});
        }
      }
      if(!out.length)throw Error("Подходящих исходников нет.");return out;
    }
    const api={
      async library(){return {projects:[...new Set([...(await shelf.list()),...backends.keys()])],vendors:vendor.packages.map(({id,version})=>({id,version})),native:!!client};},
      attach,capture,read:a=>read(a.source),write,preflight:a=>write(a,true),
      async authorize(a){if(a.source.kind==="plugin"){grant("draft.edit");grantedProjects.add(a.source.name);return true;}
        const r=root(a.source.owner);if(a.source.kind==="vba"){grant("vba.read");await client.request("vba.modules",{binding:r.id},{signal});}return true;},
    };
    signal.addEventListener("abort",()=>{
      handles?.close();
      for(const r of roots.values())if(r.id && !r.borrowed)resources.detach(r.id).catch(()=>{});
      roots.clear();
    },{once:true});
    async function restore(info) {
      if(roots.has(info.identity))return root(info.identity).info;
      if(info.kind==="studio")return attach({kind:"studio",name:info.name,write:info.write});
      if(client){
        const bound=(await resources.list()).items.find(b=>b.identity===info.identity && (!info.write || b.write));
        if(!bound)throw message("CLOSED","Подключите источник снова: "+info.name);
        const {id,...chosen}=bound;chosen.write=!!info.write && bound.write;
        roots.set(info.identity,{info:chosen,id,borrowed:true});return chosen;
      }
      const handle=(await handles.load(info.identity))?.value;
      if(!handle || await handle.queryPermission({mode:info.write?"readwrite":"read"})!=="granted")
        throw message("ACCESS_DENIED","Подключите источник снова: "+info.name);
      roots.set(info.identity,{info,handle});return info;
    }
    async function detach(identity) {
      const r=roots.get(identity);roots.delete(identity);
      if(r?.id && !r.borrowed)await resources.detach(r.id);
    }
    async function entries(node) {
      const r=root(node.owner),kind=node.kind;
      if(kind==="workbook")return [{kind:"sheets",name:"Листы"},...(host?.capabilities.vbaRead?[{kind:"modules",name:"VBA"}]:[])];
      if(kind==="sheets")return (await client.request("excel.sheets",{binding:r.id},{signal})).sheets.map(s=>({kind:"sheet",name:s.name,sheet:s.name}));
      if(kind==="modules")return (await modules(r)).map(m=>({kind:"vba",name:m.name,module:m.name,componentType:m.type}));
      if(kind==="sheet"){
        if(!host.commands?.some(c=>c.name==="excel.objects"))return [];
        return (await client.request("excel.objects",{binding:r.id,sheet:node.sheet},{signal})).items.map(o=>({...o,sheet:node.sheet}));
      }
      const prefix=node.path?node.path+"/":"";
      if(r.info.kind==="studio"){
        const found=new Map();
        for(const path of Object.keys((await pluginRecord(r.info.name)).value)){
          if(!path.startsWith(prefix))continue;
          const [name,...rest]=path.slice(prefix.length).split("/");
          found.set(name,{name,kind:rest.length?"folder":"file",path:prefix+name});
        }
        return [...found.values()];
      }
      return (await files(r,node.path)).map(e=>({kind:e.kind,name:e.name,path:prefix+e.name}));
    }
    async function selection(owner) {
      const result=await client.request("excel.selection",{binding:root(owner).id},{signal});
      if(!result.available)throw Error("Выберите прямоугольный диапазон в закреплённой книге Excel.");
      return result;
    }
    return {api,attach,capture,read,write,restore,detach,entries,selection};
  }
  return {create};
})();
