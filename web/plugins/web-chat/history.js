(function(root,build){
  const api=build();
  if(typeof module==="object"&&module.exports)module.exports=api;else root.RNowJournal=api;
})(globalThis,function(){
  "use strict";
  const fixed=["time","message","prompt","sources","instructions","skills","session"];
  const hex=async value=>[...new Uint8Array(await crypto.subtle.digest("SHA-256",new TextEncoder().encode(JSON.stringify(value))))].map(b=>b.toString(16).padStart(2,"0")).join("");
  function create(store){
    const pins=new WeakMap();
    async function body(hash,kind){
      if(typeof hash!=="string"||!/^[a-f0-9]{64}$/.test(hash))throw Error("Повреждена ссылка на снимок.");
      const rec=await store.load("snapshots/"+hash+".json");
      if(rec?.value?.schemaVersion!==1||rec.value.kind!==kind||await hex(rec.value)!==hash)throw Error("Повреждён снимок истории. "+kind);
      return rec.value.data;
    }
    async function freeze(kind,data){
      const value={schemaVersion:1,kind,data},hash=await hex(value);
      try{await store.save("snapshots/"+hash+".json",value,"missing");}
      catch(e){if(e.code!=="CONFLICT")throw e;await body(hash,kind);}
      return hash;
    }
    return {
      async load(key){
        const rec=await store.load(key);if(!rec)return null;
        if(rec.value.schemaVersion!==1 || !Array.isArray(rec.value.turns))throw Error("Неизвестный формат истории.");
        for(const t of rec.value.turns){
          const links=t.snapshots;if(!links)throw Error("Отсутствует снимок отправки.");
          Object.assign(t,await body(links.sent,"sent"));
          if(links.reply)Object.assign(t,await body(links.reply,"reply"));
          if(links.correction)t.edited=await body(links.correction,"correction");
          delete t.snapshots;pins.set(t,{...links,edited:t.edited});
        }
        return rec;
      },
      async save(key,record,expected){
        const turns=[];
        for(const t of record.turns){
          const cached=pins.get(t)||{};
          if(!cached.sent)cached.sent=await freeze("sent",Object.fromEntries(fixed.map(k=>[k,t[k]])));
          if(typeof t.raw==="string" && !cached.reply)cached.reply=await freeze("reply",{raw:t.raw,...(t.formatted && {formatted:t.formatted})});
          if(t.edited!==undefined && cached.edited!==t.edited){cached.correction=await freeze("correction",t.edited);cached.edited=t.edited;}
          pins.set(t,cached);
          const snapshots={sent:cached.sent,...(cached.reply && {reply:cached.reply}),...(cached.correction && {correction:cached.correction})};
          turns.push({...Object.fromEntries(Object.entries(t).filter(([k])=>!fixed.includes(k)&&!["raw","edited","formatted","snapshots"].includes(k))),snapshots});
        }
        // Publish references and receipts under the chat revision only after their immutable bodies exist.
        return store.save(key,{...record,turns},expected);
      }
    };
  }
  return {create};
});
