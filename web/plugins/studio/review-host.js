// The plugin owns chat storage and site transport for the lifetime of its port.
"use strict";
window.RNowReviewHost = (() => {
  const encoder=new TextEncoder();
  const sha=async bytes=>[...new Uint8Array(await crypto.subtle.digest("SHA-256",bytes))].map(x=>x.toString(16).padStart(2,"0")).join("");
  const message=(code,text)=>Object.assign(Error(text),{code});
  function storage(resources,client,signal) {
    if(!client)return RNowProject.openBrowserStore("rnow.review.v1");
    let root;
    async function dir(){signal.throwIfAborted();root ||= client.request("chat.storage",{}).then(r=>r.id).catch(e=>{root=null;throw e;});return root;}
    return {
      async list(){return (await resources.list({binding:await dir()})).items.map(i=>i.name);},
      async load(key){
        try{const {bytes,revision}=await resources.read({binding:await dir(),path:key},{signal});
          return {value:JSON.parse(new TextDecoder("utf-8",{fatal:true}).decode(bytes)),revision};}
        catch(e){if(e.code!=="NOT_FOUND")throw e;}
      },
      async save(key,value,expected){const bytes=encoder.encode(JSON.stringify(value));return (await resources.write({binding:await dir(),path:key},bytes,expected,{signal})).revision;},
      async close(){if(root)await resources.detach(await root).catch(()=>{});}
    };
  }
  const validKey=k=>/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\.(?:node|chat)\.json$/.test(k);
  const snapshotKey=k=>/^snapshots\/[a-f0-9]{64}\.json$/.test(k);
  async function create(options) {
    const {client,resources,host,signal,manifest}=options;
    if(!manifest.permissions.includes("chat.ui"))throw message("ACCESS_DENIED","Для веб-чата требуется chat.ui.");
    const db=storage(resources,client,signal);
    const sources=RNowSources.create({...options,permissions:manifest.permissions});
    let remote,remoteUrl,opening=Promise.resolve(),incoming=options.incoming;
    function grant(permission){if(!manifest.permissions.includes(permission))throw message("ACCESS_DENIED","Право отсутствует: "+permission);}
    const handlers={
      ...sources.api,
      incoming(){const draft=incoming;incoming=null;return draft||null;},
      returnReply(reply){return options.returnReply(reply);},
      async profile({url,profile,expected}){
        const key=await sha(encoder.encode(new URL(RNowChat.address(url)).origin))+".profile.json";
        if(profile===undefined){
          const rec=await db.load(key);if(!rec)return null;
          if(rec.value?.schemaVersion!==1 || !rec.value.selectors)throw Error("Неизвестный формат профиля сайта.");
          return {...rec,value:rec.value.selectors};
        }
        return db.save(key,{schemaVersion:1,selectors:profile},expected);
      },
      async nodes(){const names=(await db.list()).filter(k=>validKey(k)&&k.endsWith(".node.json"));
        const nodes=[];
        for(const key of names){const rec=await db.load(key);if(!rec)continue;
          const n=rec.value;if(n.schemaVersion!==1 || n.id+".node.json"!==key || !["project","chat"].includes(n.kind) || typeof n.name!=="string")
            throw Error("Повреждён каталог проектов и чатов.");
          nodes.push(n);
        }
        return nodes;},
      async load({key}){if(!validKey(key) && !snapshotKey(key))throw Error("Неизвестный ключ истории.");return (await db.load(key))||null;},
      async save({key,value,expected}){if((!validKey(key) && !(snapshotKey(key) && expected==="missing")) || value?.schemaVersion!==1)throw Error("Неизвестный формат истории.");return db.save(key,value,expected);},
      async open({url}){grant("chat.ui");if(!client||!host?.capabilities.chat)throw Error("Управление внешним сайтом доступно в Excel для Windows.");
        const job=opening.then(async()=>{signal.throwIfAborted();if(remoteUrl!==url){await remote?.dispose();remote=RNowChat.create(client,url);remoteUrl=url;}await remote.open();});opening=job.catch(()=>{});await job;return true;},
      async site({op,value,session}){grant("chat.ui");if(!remote)throw Error("Сначала откройте сайт.");if(!["state","profile","pick","picked","cancelPick","new","select","model","stop","edit"].includes(op))throw Error("Неизвестное управление.");return remote.action(op,value,session);},
      async submit({prompt,session,replaceRun}){grant("chat.ui");return remote.submit(prompt,session,replaceRun);},
      async upload({files,session}){grant("chat.ui");await remote.upload(files,session);return true;},
      async reply({session,manual}){grant("chat.ui");return remote.capture(session,manual);}
    };
    signal.addEventListener("abort",()=>{opening.finally(()=>remote?.dispose()).catch(()=>{});db.close()?.catch?.(()=>{});},{once:true});
    return {describe:()=>Object.keys(handlers).map(name=>({name:"review."+name})),
      async call(name,a){signal.throwIfAborted();const n=name.slice(7);if(!name.startsWith("review.")||!Object.hasOwn(handlers,n))throw Error("Неизвестная операция.");return handlers[n](a||{});}};
  }
  return {create};
})();
