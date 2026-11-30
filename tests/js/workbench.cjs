"use strict";
// Real UI controllers against a tiny deterministic DOM/host substitute.
// Does not render CSS or execute VBA, native WebView2, or Excel.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

class Element {
  constructor(tag="div", id="") { Object.assign(this,{tagName:tag.toUpperCase(),id,children:[],listeners:{},attributes:{},dataset:{},value:"",textContent:"",disabled:false,hidden:false,returnValue:"",open:false});
    this.classes=new Set();this.classList={add:n=>this.classes.add(n),toggle:(n,b)=>{ if(b===undefined)b=!this.classes.has(n); if(b)this.classes.add(n);else this.classes.delete(n);return b;}}; }
  append(...nodes){for(const n of nodes){n.parent=this;this.children.push(n);}}
  prepend(node){node.parent=this;this.children.unshift(node);}
  replaceChildren(...nodes){this.children=[];this.append(...nodes);}
  remove(){if(this.parent)this.parent.children=this.parent.children.filter(n=>n!==this);}
  get lastElementChild(){return this.children[this.children.length-1];}
  setAttribute(k,v){this.attributes[k]=v;}
  addEventListener(n,fn){(this.listeners[n]||=(new Set())).add(fn);}
  removeEventListener(n,fn){this.listeners[n]?.delete(fn);}
  async emit(n,event={}){for(const fn of [...(this.listeners[n]||[])])await fn(event);}
  click(){return this.disabled?Promise.resolve():this.emit("click");}
  showModal(){this.open=true;}
  close(value){if(value!==undefined)this.returnValue=value;this.open=false;void this.emit("close");}
  focus(){} select(){}
}
function descendants(node, tag){return node.children.flatMap(x=>[...(x.tagName===tag?[x]:[]),...descendants(x,tag)]);}
const delay=()=>new Promise(r=>setImmediate(r));
async function flush(){for(let i=0;i<8;i++)await delay();}

async function harness({write=true,noHost=false,large=false}={}) {
  const html=fs.readFileSync(path.join(__dirname,"../../web/plugins/workbench/index.html"),"utf8");
  const nodes=new Map();
  for(const match of html.matchAll(/<([a-z][a-z0-9]*)\b[^>]*\bid="([^"]+)"[^>]*>/gi))nodes.set(match[2],new Element(match[1],match[2]));
  const doc=new Element("document");
  doc.readyState="loading";doc.documentElement=new Element("html");
  doc.getElementById=id=>{assert.ok(nodes.has(id),"UI references missing id "+id);return nodes.get(id);};
  doc.createElement=tag=>new Element(tag);
  const address=large?"A1:T50":"A1:B2", rows=large?50:2, columns=large?20:2;
  nodes.get("address").value=address;
  const listeners=new Set(), sent=[];
  let matrix=large?Array.from({length:50},(_,r)=>Array.from({length:20},(_,c)=>r*20+c)):[[1,"001"],[false,null]], failNextRead=false;
  const info={protocolVersion:1,sessionId:"s1",pageId:"p1",appId:"builtin",appName:"Table Workbench",appRoot:"C:\\Apps\\demo",sourceKind:"bundled",hostMode:"modeless",architecture:"x86",version:"2.0",workbook:"Book.xlsx",activeSheet:"Data",dateSystem:"1900",limits:{maxCells:10000,maxMessageChars:1048576,maxPendingMessages:32},capabilities:{read:true,write}};
  function respond(message,result,error){queueMicrotask(()=>{for(const fn of listeners)fn({data:error?{v:1,id:message.id,ok:false,error}:{v:1,id:message.id,ok:true,result}});});}
  const transport={addEventListener:(n,fn)=>listeners.add(fn),removeEventListener:(n,fn)=>listeners.delete(fn),postMessage(message){
    sent.push(JSON.parse(JSON.stringify(message)));
    assert.equal(message.v,1);
    if(message.method!=="app.info"){assert.equal(message.sessionId,"s1");assert.equal(message.pageId,"p1");}
    if(message.method==="app.info")respond(message,info);
    else if(message.method==="excel.sheets")respond(message,{sheets:[{name:"Data",visible:true,protected:false}]});
    else if(message.method==="excel.readRange"){
      if(failNextRead){failNextRead=false;respond(message,null,{code:"READ_FAILED",message:"Read failed after write"});}
      else respond(message,{sheet:"Data",address,rows,columns,values:matrix});
    } else if(message.method==="excel.writeRange"){
      matrix=JSON.parse(JSON.stringify(message.params.values));
      respond(message,{sheet:"Data",address,writtenRows:rows,writtenColumns:columns,verified:true});
    } else if(message.method==="excel.selection")respond(message,{available:true,sheet:"Data",address:"A1:B2"});
    else throw Error("Unknown command "+message.method);
  }};
  const store=new Map();
  const window={setTimeout,clearTimeout,addEventListener:(...args)=>doc.addEventListener(...args),localStorage:{getItem:k=>store.get(k)||null,setItem:(k,v)=>store.set(k,v)},chrome:noHost?undefined:{webview:transport}};
  const context=vm.createContext({window,document:doc,console});
  for(const file of ["core/bridge.js","ui/shell.js","plugins/workbench/app.js"])vm.runInContext(fs.readFileSync(path.join(__dirname,"../../web/"+file),"utf8"),context,{filename:file});
  await doc.emit("DOMContentLoaded");await flush();
  return {nodes,doc,context,window,store,sent,info,readFailure:()=>{failNextRead=true;},value:()=>matrix,
    editors:()=>descendants(nodes.get("grid"),"TEXTAREA"),
    close:async()=>{await doc.emit("pagehide");await flush();}};
}
let count=0;
async function test(name,fn){await fn();count++;console.log("PASS "+name);}
(async()=>{
  await test("Connected UI fills actual context, reads/edits/writes and verifies with readback",async()=>{
    const h=await harness();
    assert.equal(h.nodes.get("status").textContent,"Excel подключён");
    assert.equal(h.nodes.get("info-architecture").textContent,"x86");
    assert.equal(h.nodes.get("context-book").textContent,"Book.xlsx");
    await h.nodes.get("read").click();
    assert.equal(h.editors().length,4);
    assert.equal(h.nodes.get("write").disabled,true,"Unchanged matrix must not be written");
    h.editors()[0].value="=1+1";await h.editors()[0].emit("input");
    assert.equal(h.nodes.get("write").disabled,false);
    await h.nodes.get("write").click();
    assert.deepEqual(h.sent.slice(-2).map(x=>x.method),["excel.writeRange","excel.readRange"]);
    assert.equal(h.value()[0][0],"=1+1");
    assert.match(h.nodes.get("message").textContent,/Записано и перечитано/);
    assert.equal(h.nodes.get("write").disabled,true);
    await h.close();
  });
  await test("Verified write followed by failed read is clearly marked and no duplicate write is sent",async()=>{
    const h=await harness();await h.nodes.get("read").click();
    h.editors()[0].value="8";await h.editors()[0].emit("input");h.readFailure();
    await h.nodes.get("write").click();
    assert.match(h.nodes.get("message").textContent,/Запись подтверждена хостом, но последующее чтение не удалось/);
    assert.equal(h.nodes.get("write").disabled,true);
    assert.equal(h.nodes.get("last-error-code").textContent,"READ_FAILED");
    const writes=h.sent.filter(x=>x.method==="excel.writeRange").length;
    await h.nodes.get("write").click();assert.equal(h.sent.filter(x=>x.method==="excel.writeRange").length,writes);
    await h.nodes.get("read").click();assert.equal(h.nodes.get("grid").disabled,false);
    assert.equal(h.editors()[0].value,"8");await h.close();
  });
  await test("Read-only host disables edits and writes; missing host stays explicitly disconnected",async()=>{
    const h=await harness({write:false});await h.nodes.get("read").click();
    assert.equal(h.nodes.get("grid").disabled,true);assert.equal(h.nodes.get("write").disabled,true);
    assert.equal(h.nodes.get("context-access").textContent,"Только чтение");await h.close();
    const d=await harness({noHost:true});assert.equal(d.nodes.get("status").textContent,"Нет подключения");
    assert.equal(d.nodes.get("read").disabled,true);assert.equal(d.nodes.get("write").disabled,true);
    assert.equal(d.nodes.get("last-error-code").textContent,"NO_HOST");await d.close();
  });
  await test("Navigation, theme, collapse state and selectable diagnostics use actual DOM IDs",async()=>{
    const h=await harness();await h.nodes.get("nav-application").click();
    assert.equal(h.nodes.get("view-data").hidden,true);assert.equal(h.nodes.get("view-application").hidden,false);
    await h.nodes.get("theme").click();assert.equal(h.doc.documentElement.dataset.theme,"dark");
    await h.nodes.get("toggle-inspector").click();assert.equal(h.nodes.get("toggle-inspector").attributes["aria-expanded"],"false");
    assert.equal(JSON.parse([...h.store.values()][0]).inspectorCollapsed,true);
    await h.nodes.get("show-diagnostics").click();assert.equal(h.nodes.get("diagnostic-dialog").open,true);
    assert.match(h.nodes.get("diagnostic-text").value,/x86/);assert.match(h.nodes.get("diagnostic-text").value,/app.info/);
    await h.nodes.get("close-diagnostics").click();assert.equal(h.nodes.get("diagnostic-dialog").open,false);
    await h.nodes.get("clear-rpc").click();assert.equal(h.nodes.get("rpc-count").textContent,"0");await h.close();
  });
  await test("Unsaved editor data is only discarded after explicit confirmation",async()=>{
    const h=await harness();await h.nodes.get("read").click();
    h.editors()[0].value="99";await h.editors()[0].emit("input");
    const pending=h.nodes.get("read").click();await flush();assert.equal(h.nodes.get("discard-dialog").open,true);
    await h.nodes.get("discard-cancel").click();await pending;assert.equal(h.editors()[0].value,"99");
    const accepted=h.nodes.get("read").click();await flush();await h.nodes.get("discard-accept").click();await accepted;
    assert.equal(h.editors()[0].value,"1");await h.close();
  });
  await test("Large ranges render at most 288 editors while changes survive row and column paging",async()=>{
    const h=await harness({large:true});await h.nodes.get("read").click();
    assert.equal(h.editors().length,288);assert.equal(h.nodes.get("table-pagination").hidden,false);
    h.editors()[0].value="10000";await h.editors()[0].emit("input");
    await h.nodes.get("next-rows").click();await h.nodes.get("next-columns").click();
    assert.equal(h.editors().length,192);assert.equal(h.editors()[0].value,"492");
    h.editors()[0].value="20000";await h.editors()[0].emit("input");
    await h.nodes.get("prev-rows").click();await h.nodes.get("prev-columns").click();
    assert.equal(h.editors()[0].value,"10000");
    await h.nodes.get("write").click();
    assert.equal(h.value()[0][0],10000);assert.equal(h.value()[24][12],20000);
    assert.equal(h.value()[49][19],999);assert.equal(h.editors().length,288);await h.close();
  });
  console.log("\n"+count+" workbench integration tests passed with substituted DOM/host. CSS rendering and native execution are not covered.");
})().catch(e=>{console.error(e);process.exitCode=1;});
