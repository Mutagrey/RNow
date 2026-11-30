"use strict";
(() => {
  const $ = id => document.getElementById(id);
  const client = RNBridge.createClient(window.chrome?.webview,{timeoutMs:60000});
  let stop;
  $("cancel").onclick = () => stop?.abort();
  $("run").onclick = async () => {
    $("result").textContent = "Подключение к хосту…";
    $("run").disabled = true; $("cancel").disabled = false; $("progress").value=0;
    stop = new AbortController(); const service=RNowResources.create(client);
    let phase="bridge", title="RNow", binding, path;
    const size=32*1024*1024, blockSize=262144;
    try {
      const info=await client.request("app.info",{}); title += " " + info.version + " / Excel " + info.architecture;
      phase="выбор папки";
      binding=(await service.attach("folder","write")).id;
      path="rnow-stream-"+crypto.randomUUID()+".bin"; const target={binding,path};
      const options={signal:stop.signal};
      phase="запись"; $("result").textContent=title+"\n32 МиБ · "+phase;
      async function* pattern() {
        const block=new Uint8Array(blockSize);
        for(let i=0;i<size/blockSize;i++){block.fill(i);yield block;$("progress").value++;}
      }
      const receipt=await service.writeStream(target,pattern(),size,"missing",options);
      phase="чтение"; $("result").textContent=title+"\n32 МиБ · "+phase;
      const stream=await service.readStream(target,options);
      let offset=0;
      try {
        if(stream.revision!==receipt.revision || stream.size!==size)throw Error("Ревизия или размер изменились");
        for await(const bytes of stream){
          for(let i=0;i<bytes.length;i++)if(bytes[i]!==Math.floor((offset+i)/blockSize))throw Error("Байт "+(offset+i));
          offset+=bytes.length;$("progress").value++;
        }
      } finally { await stream.close(); }
      if(offset!==size)throw Error("Неполная передача");
      $("result").textContent=title+"\nPASS · 32 МиБ · запись и чтение\n"+path;
    }catch(e){$("result").textContent=title+"\n"+(stop.signal.aborted?"CANCELLED":"FAIL")+" · "+phase+"\n"+(e.message||e);}
    finally{if(binding)await service.detach(binding).catch(()=>{});await service.dispose();$("run").disabled=false;$("cancel").disabled=true;}
  };
  $("run").disabled = false;
  window.addEventListener("pagehide",()=>{stop?.abort();client.dispose();},{once:true});
})();
