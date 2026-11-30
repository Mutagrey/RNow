(function (root, build) {
  const api=build();
  if (typeof module==="object" && module.exports) module.exports=api;
  else root.RNowChat=api;
})(globalThis,function () {
  "use strict";
  function address(value) {
    const url=new URL(value);
    if(url.username || url.password || url.href.length>2048 ||
      !(url.protocol==="https:" || url.protocol==="http:" && url.hostname==="127.0.0.1" && url.port))
      throw Error("Укажите HTTPS-адрес сайта или локальный тестовый адрес с портом.");
    return url.href;
  }
  function pause(ms,signal) {
    return new Promise((resolve,reject)=>{
      signal.throwIfAborted();
      const stop=()=>{clearTimeout(timer);reject(signal.reason);};
      const timer=setTimeout(()=>{signal.removeEventListener("abort",stop);resolve();},ms);
      signal.addEventListener("abort",stop,{once:true});
    });
  }
  function create(client,value,{interval=300,legacy=false}={}) {
    const url=address(value),scope=new AbortController();
    let chatId,opening,queue=Promise.resolve();
    async function execute(name,value="",session="",signal=scope.signal) {
      signal.throwIfAborted();
      if(!chatId)throw Error("Сначала откройте сайт.");
      const {ticket}=await client.request("chat.action",{action:name,value,session,chatId},{signal});
      for(let i=0;i<90;i++){
        signal.throwIfAborted();
        const r=await client.request("chat.result",{ticket,chatId},{signal});
        if(!r.pending) {
          if(!r.value?.ok)throw Object.assign(Error(r.value?.code || "Ошибка внешнего сайта."),{code:r.value?.code});
          return r.value;
        }
        await pause(interval,signal);
      }
      throw Error("Внешний сайт не ответил вовремя.");
    }
    function action(...args){const next=queue.then(()=>execute(...args));queue=next.catch(()=>{});return next;}
    async function stage(value,session) {
      const id=crypto.randomUUID();
      await action("begin",JSON.stringify({id,length:value.length}),session);
      for(let offset=0;offset<value.length;){
        let end=Math.min(value.length,offset+100000),payload;
        // Bound the encoded control envelope too, including JSON escape expansion.
        for(;;){
          if(end<value.length && /[\uD800-\uDBFF]/.test(value[end-1]))end--;
          payload=JSON.stringify({id,offset,text:value.slice(offset,end)});
          if(payload.length<=128000)break;
          end=offset+Math.floor((end-offset)/2);
        }
        await action("part",payload,session);offset=end;
      }
      return id;
    }
    return {action,
      async open(){if(!opening)opening=client.request("chat.open",legacy?{origin:new URL(url).origin}:{url}).then(r=>{chatId=r.chatId;}).catch(e=>{opening=null;throw e;});await opening;},
      async submit(prompt,session,replaceRun){
        const id=await stage(prompt,session);
        if(replaceRun){
          await action("edit",replaceRun,session);
          for(let i=0;i<20;i++){
            if((await action("state","",session)).ready)break;
            await pause(interval,scope.signal);
          }
        }
        return action("submit",id,session);
      },
      async upload(files,session){
        const batch=crypto.randomUUID();
        for(const [index,file] of files.entries()){
          const id=await stage(file.base64,session);
          await action("upload",JSON.stringify({id,name:file.filename,type:file.mime,batch,index,total:files.length}),session);
        }
      },
      async capture(session,manual=false){
        const {id,length,formattedLength}=await action("capture",manual?"manual":"",session);
        async function read(size,formatted) {
          if(!Number.isSafeInteger(size)||size<0||size>4*1024*1024)throw Error("Неверный размер ответа.");
          const parts=[];
          for(let offset=0;offset<size;){
            const {text}=await action("read",JSON.stringify({id,offset,formatted}),session);
            if(typeof text!=="string"||!text.length||offset+text.length>size)throw Error("Неполный ответ.");
            parts.push(text);offset+=text.length;
          }
          return parts.join("");
        }
        const raw=await read(length,false);
        return {raw,...(formattedLength?{formatted:await read(formattedLength,true)}:{})};
      },
      async dispose(){scope.abort();if(opening)await opening.catch(()=>{});if(chatId){const id=chatId;chatId=null;await client.request("chat.close",{chatId:id});}}
    };
  }
  return {address,create};
});
