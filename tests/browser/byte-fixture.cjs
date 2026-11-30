// Test-only file service for the Windows diagnostic UI over a real browser HTTP connection.
const fs = require("node:fs/promises"), path = require("node:path");
const {randomUUID}=require("node:crypto");
function createBytes(dir) {
  const leases=new Map(),page=randomUUID();
  const file=path.join(dir,"stream-test.bin");
  let revision="missing", reads=0, writes=0;
  async function command(method,p) {
    if(method==="resources.attach")return {id:"selected-folder",kind:"folder",name:"Test",write:true};
    if(method==="resources.detach")return {};
    if(method==="files.openWrite" || method==="files.openRead"){
      if(p.binding!=="selected-folder" || !/^rnow-stream-[a-f0-9-]+\.bin$/.test(p.path))throw Error("Test binding mismatch");
      const write=method==="files.openWrite";
      if(write && p.expectedRevision!==revision)throw Error("CONFLICT");
      const id=randomUUID(),handle=await fs.open(file,write?"wx":"r"),size=write?p.size:(await handle.stat()).size;
      leases.set(id,{handle,write,offset:0,size});
      return {lease:id,url:"/.rnow-data/"+page+"/"+id+"/",size,revision,chunkSize:262144};
    }
    const l=leases.get(p.lease);
    if(method==="files.close"){if(l){await l.handle.close();leases.delete(p.lease);}return {};}
    if(method!=="files.commit" || !l?.write || l.offset!==l.size)throw Error("Incomplete fixture write");
    await l.handle.close();leases.delete(p.lease);revision=randomUUID();return {size:l.size,revision};
  }
  async function route(req,res){
    const url=new URL(req.url,"http://localhost");
    if(!url.pathname.startsWith("/.rnow-data/"))return false;
    try {
      const [, ,token,id,offset]=url.pathname.split("/"), l=leases.get(id);
      if (!l || token!==page || l.offset!==+offset || l.offset>=l.size) throw Error("Stale cursor");
      const n=Math.min(262144,l.size-l.offset);
      if(l.write){
        if(req.method!=="PUT")throw Error("Wrong verb");
        let length=0;
        for await(const part of req){
          if(length + part.length>n)throw Error("Too large");
          const r=await l.handle.write(part,0,part.length,l.offset+length);
          if(r.bytesWritten!==part.length)throw Error("Short write");length+=part.length;
        }
        if(length!==n)throw Error("Partial chunk");writes++;l.offset+=n;res.writeHead(200).end();
      } else {
        if(req.method!=="GET")throw Error("Wrong verb");
        const bytes=Buffer.alloc(n),r=await l.handle.read(bytes,0,n,l.offset);
        if(r.bytesRead!==n)throw Error("Short read");reads++;l.offset+=n;
        res.writeHead(200,{"Content-Type":"application/octet-stream","Cache-Control":"no-store"}).end(bytes);
      }
    }catch{res.writeHead(409).end();}
    return true;
  }
  return {command,route,get counts(){return {reads,writes};},async close(){for(const lease of leases.values())await lease.handle.close();leases.clear();}};
}
module.exports={createBytes};
