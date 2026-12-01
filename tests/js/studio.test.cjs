const { test } = require("node:test");
const assert = require("node:assert/strict");
const { create: resources } = require("../../web/core/resources.js");
const P = require("../../web/plugins/studio/project.js");
const tools = require("../../web/core/tools.js"), catalog = require("../../web/core/tools.json");
const { createHash, randomUUID } = require("node:crypto");
const { readFileSync } = require("node:fs"), path = require("node:path");
const err = code => Object.assign(Error(code),{code});

// Control/data plane fixture only. Real Win32 locking and STA dispatch require Windows.
function files() {
  const leases = new Map(), saved = new Map(), events = [];
  const client = { async request(name, p) {
    const key = p.binding + "/" + p.path;
    if (name === "files.openRead" || name === "files.openWrite") {
      const source = saved.get(key), write = name === "files.openWrite";
      if (!write && !source) throw err("NOT_FOUND");
      if (write && p.expectedRevision !== (source?.revision || "missing")) throw err("CONFLICT");
      const lease = randomUUID(), revision = source?.revision || "missing";
      const size = write ? p.size : source.bytes.length;
      leases.set(lease,{write,revision,key,bytes:write ? Buffer.alloc(size) : source.bytes,offset:0});
      events.push([name,lease]); return {lease,size,revision,chunkSize:262144,url:"/.rnow-data/aa/"+lease+"/"};
    }
    const item = leases.get(p.lease);
    if (name === "files.close") { leases.delete(p.lease); return {}; }
    if (!item) throw err("STALE_CURSOR");
    if (item.offset !== item.bytes.length) throw err("INCOMPLETE");
    if ((saved.get(item.key)?.revision || "missing") !== item.revision) throw err("CONFLICT");
    const revision = randomUUID();
    saved.set(item.key,{revision,bytes:item.bytes}); leases.delete(p.lease); return {revision,size:item.bytes.length};
  }};
  async function fetchBytes(url,options) {
    const [,lease,n] = url.match(/\/([a-f0-9-]+)\/(\d+)$/);
    const item = leases.get(lease);
    if (!item || item.offset !== +n) return {ok:false};
    const before = item.offset, size = Math.min(item.bytes.length-before,262144);
    if (options.method === "PUT") {
      assert(item.write); assert.equal(options.body.length,size); item.bytes.set(options.body,before);
    }
    item.offset += size; events.push([options.method,before,size]);
    return {ok:true, arrayBuffer:async () => item.bytes.subarray(before,before+size)};
  }
  return {client,fetchBytes,leases,saved,events};
}
test("32 MiB use bounded pulls and binary bodies, read lease closes on early stop",async () => {
  const f=files(), r=resources(f.client,f.fetchBytes), t={binding:"folder",path:"book.xlsx"}, size=32*1024*1024;
  const chunk=Buffer.alloc(1024*1024,213);
  async function* source(){for(let i=0;i<32;i++)yield chunk;}
  const receipt=await r.writeStream(t,source(),size,"missing");
  assert.equal(receipt.size,size); assert.equal(f.events.filter(v=>v[0]==="PUT").length,128);
  const s=await r.readStream(t); assert.equal(s.revision,receipt.revision);
  for await(const part of s){assert.equal(part.length,262144); break;}
  assert.equal(f.events.filter(v=>v[0]==="GET").length,1);assert.equal(f.leases.size,0);
  const all=await r.read(t);assert.equal(all.bytes.length,size);
  assert.equal(createHash("sha256").update(all.bytes).digest("hex"),createHash("sha256").update(Buffer.alloc(size,213)).digest("hex"));
  await r.dispose();
});
test("two open writers race commit, cancel and short writes preserve the last commit",async () => {
  const f=files(), a=resources(f.client,f.fetchBytes), b=resources(f.client,f.fetchBytes), t={binding:"A",path:"project"};
  let release, reached; const ready=new Promise(r=>{reached=r}), hold=new Promise(r=>{release=r});
  async function* blocked(){reached();await hold;yield Buffer.from("first");}
  const slow=a.writeStream(t,blocked(),5,"missing"); await ready;
  const {revision}=await b.write(t,Buffer.from("second"),"missing");release();await assert.rejects(slow,{code:"CONFLICT"});
  const controller=new AbortController();
  async function* abort(){yield Buffer.alloc(262144);controller.abort();yield Buffer.alloc(2);}
  await assert.rejects(a.writeStream(t,abort(),262146,revision,{signal:controller.signal}),{name:"AbortError"});
  await assert.rejects(a.writeStream(t,[Buffer.from("x")],2,revision),{code:"INCOMPLETE"});
  assert.equal(f.leases.size,0);assert.equal(Buffer.from((await b.read(t)).bytes).toString(),"second");
  const zero=await a.write(t,new Uint8Array(),revision);assert.equal(zero.size,0);
});
test("late native receipt after abort releases the lease and uncertain commit requires readback",async () => {
  const f=files(), ctl=new AbortController(), target={binding:"a",path:"x"};
  const c={request:async (name,p)=>{const v=await f.client.request(name,p); if(name==="files.openWrite")ctl.abort();return v;}};
  await assert.rejects(resources(c,f.fetchBytes).write(target,new Uint8Array(), "missing",{signal:ctl.signal}),{name:"AbortError"});assert.equal(f.leases.size,0);
  const lost={request:async (name,p)=>{const v=await f.client.request(name,p);if(name==="files.commit")throw err("TIMEOUT");return v;}};
  await assert.rejects(resources(lost,f.fetchBytes).write(target,Buffer.from("ok"),"missing"),{code:"WRITE_OUTCOME_UNKNOWN"});
  assert.equal(Buffer.from((await resources(f.client,f.fetchBytes).read(target)).bytes).toString(),"ok");
});
test("immutable release, draft, rollback, missing dependency and future project format",() => {
  const seed=P.fresh("Demo"), a=P.activate(seed,{});a.draft["app.js"]="next";
  assert.notEqual(a.releases[0].files["app.js"],a.draft["app.js"]);assert.equal(seed.active,null);
  assert.throws(()=>P.activate(a,{}),/Версия уже/);
  const m=JSON.parse(a.draft["plugin.json"]);m.version="1.1.0"; m.dependencies={"pdf-lib":"1.17.1"};
  a.draft["plugin.json"]=JSON.stringify(m);assert.throws(()=>P.activate(a,{}),/Недоступна/);
  const b=P.activate(a,{"pdf-lib":"1.17.1"});const c=P.rollback(b,"1.0.0");
  assert.equal(c.draft["app.js"],"next");assert.equal(b.active,"1.1.0");
  for (const bad of ["a/../b","a\\b","a/__proto__","/escape","node:bad"]) assert.throws(()=>P.path(bad));
  assert.throws(()=>P.verify({...a,formatVersion:999}));assert.throws(()=>P.rollback(a,"bogus"));
});
test("agent sees the selected schema only, arguments are validated and late results are discarded",async()=>{
  let count=0,finish;const ctrl=new AbortController();
  const t=tools.create(catalog,["draft.edit","pdf.pages"],{"draft.edit":async ()=>{count++;return new Promise(r=>finish=r);}},ctrl.signal);
  assert.deepEqual(t.describe().map(v=>v.name),["draft.edit"]);await assert.rejects(t.call("resources.write",{}));
  await assert.rejects(t.call("draft.edit",{path:"x",text:"y",extra:1}));assert.equal(count,0);
  const result=t.call("draft.edit",{path:"x",text:"change"});ctrl.abort();finish("late");
  await assert.rejects(result,{name:"AbortError"});
});
test("local vendor assets match the pinned inventory, actual SheetJS and pdf-lib decode their own output",async()=>{
  const v=require("../../web/vendor/catalog.json"),root=path.join(__dirname,"../../web");
  assert.deepEqual(v.packages.map(p=>p.id),["codemirror","sheetjs","pdf-lib","vis-network"]);
  for(const p of v.packages)for(const f of [...p.files,{path:p.licenseFile,sha256:p.licenseSha256},...(p.additionalLicenses||[])]) {
    assert.equal(createHash("sha256").update(readFileSync(path.join(root,f.path))).digest("hex"),f.sha256);
  }
  const XLSX=require("../../web/vendor/sheetjs/xlsx.full.min.js"), pdf=require("../../web/vendor/pdf-lib/pdf-lib.min.js");
  const b=XLSX.utils.book_new();XLSX.utils.book_append_sheet(b,XLSX.utils.aoa_to_sheet([["abc"]]),"Data");
  assert.deepEqual(XLSX.read(XLSX.write(b,{type:"buffer",bookType:"xlsx"}),{bookSheets:true}).SheetNames,["Data"]);
  const doc=await pdf.PDFDocument.create();doc.addPage();const bytes=await doc.save();assert.equal((await pdf.PDFDocument.load(bytes)).getPageCount(),1);
});
test("published schemas accept all shipped project manifests and reject malformed stored data",()=>{
  const {load,validate}=require("../../tools/validate.cjs"), plugin=load("config/schemas/plugin-v1.json"), storage=load("config/schemas/project-v1.json");
  for(const dir of ["studio","web-chat"])validate(plugin,load("web/plugins/"+dir+"/plugin.json"));
  const state=P.activate(P.fresh("Schema"),{});
  validate(storage,state);
  assert.throws(()=>validate(storage,{...state,draft:{bad:7}}));
  const broken=structuredClone(state);broken.releases[0].version="3.0.0";assert.throws(()=>P.verify(broken));
});
test("UTF-8 text observes editor size limits and closes a rejected lease before pulling bytes",async()=>{
  const f=files(),service=resources(f.client,f.fetchBytes),data=Buffer.from("я".repeat(145000)),target={binding:"folder",path:"text.txt"};
  await service.write(target,data,"missing");
  await assert.rejects(service.readText(target,{maxBytes:16}),{code:"LIMIT_EXCEEDED"});assert.equal(f.leases.size,0);
  assert.equal(f.events.filter(v=>v[0]==="GET").length,0);
  assert.equal((await service.readText(target)).text.length,145000);
});
test("aborting a stalled input producer releases the write lease immediately",async()=>{
  const f=files(),service=resources(f.client,f.fetchBytes),controller=new AbortController();
  let ready,returned=false;const waiting=new Promise(r=>{ready=r;});
  const input={ [Symbol.asyncIterator](){return this;}, next(){ready();return new Promise(()=>{});}, return(){returned=true;return {done:true};} };
  const job=service.writeStream({binding:"a",path:"never"},input,5,"missing",{signal:controller.signal});
  await waiting;controller.abort();await assert.rejects(job,{name:"AbortError"});
  assert(returned);assert.equal(f.leases.size,0);assert.equal(f.saved.size,0);
});
