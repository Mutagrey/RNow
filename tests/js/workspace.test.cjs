const {test}=require("node:test"), assert=require("node:assert/strict");
const W=require("../../web/packages/workspace.js"),R=require("../../web/packages/review.js"),P=require("../../web/plugins/studio/project.js");
test("Markdown sections preserve source offsets, nested sections and fenced code",()=>{
  const text="# Private\r\nsecret\r\n## Rules\r\napply\r\n```js\r\n# code\r\n```\r\n### Corner\r\nvalue\r\n## Next\r\nprivate";
  const h=W.sections(text);assert.deepEqual(h.map(s=>s.title),["Private","Rules","Corner","Next"]);
  const s=W.excerpt({owner:"folder",name:"Guide.md",text,revision:"r1",path:"Guide.md"},h[1].start,h[1].end,"Rules");
  assert.equal(s.writable,false);assert.equal(s.revision,"r1");assert.match(s.text,/### Corner/);assert.doesNotMatch(s.text,/Next|secret/);
});
test("reselecting a source retains its target while earlier frozen requests retain their bytes",()=>{
  const d=W.draft(),f={owner:"app",kind:"file",name:"app.js",path:"app.js",text:"one",revision:"r1",writable:true};
  d.message="Check";W.add(d,f);const before=W.freeze(d,R);
  f.text="two";f.revision="r2";W.add(d,f);const after=W.freeze(d,R);
  assert.equal(d.sources.length,1);assert.equal(after.sources[0].ref,"T1");assert.equal(before.sources[0].text,"one");assert.match(after.prompt,/two/);
  W.add(d,{...f,owner:"other"});assert.equal(d.sources[1].ref,"T2");assert.notEqual(before.id,after.id);
});
test("wiki graph resolves relative and unambiguous local links and preserves root boundaries",()=>{
  const note=(owner,path,text="")=>({owner,path,text});const docs=[note("wiki","a/Index.md","[[Rule#Intro]] [Back](../Top.md) [[Unknown]]\n```\n[[Hidden]]\n```"),note("wiki","a/Rule.md"),note("wiki","Top.md"),note("wiki","Hidden.md"),note("other","a/Rule.md")];
  const {nodes,edges}=W.wikiGraph(docs);assert.equal(nodes.length,5);assert.deepEqual(edges.map(e=>JSON.parse(e.to)),[["wiki","a/Rule.md"],["wiki","Top.md"]]);
});
test("published versions remain distinct and transitive dependencies precede consumers",()=>{
  const catalog={packages:[]};
  const publish=(id,v,deps={})=>{const p=P.publishLibrary(id,v,"globalThis.x=1",deps,catalog);catalog.packages.push(p);return p;};
  publish("team.format","1.0.0");publish("team.format","1.1.0");publish("team.view","1.0.0",{"team.format":"1.0.0"});
  assert.deepEqual(P.orderedLibraries({"team.view":"1.0.0"},catalog).map(p=>p.id+"@"+p.version),["team.format@1.0.0","team.view@1.0.0"]);
  assert.throws(()=>publish("team.format","1.0.0"));assert.throws(()=>publish("rnow.project","9.0.0"));
  assert.throws(()=>P.orderedLibraries({"team.view":"1.0.0","team.format":"1.1.0"},catalog),/Конфликт/);
  assert.throws(()=>publish("team.loop","1.0.0",{"team.loop":"1.0.0"}),/Цикл/);
});
test("only the matching frozen workspace request accepts a remote reply, retries preserve the original",()=>{
  const turn={ticket:"t",prompt:"selected"};
  assert.throws(()=>W.receive(turn,{ticket:"other",prompt:"selected",raw:"bad"}));
  assert.throws(()=>W.receive(turn,{ticket:"t",prompt:"another",raw:"bad"}));
  W.receive(turn,{ticket:"t",prompt:"selected",raw:"raw",formatted:"fenced"});
  W.receive(turn,{ticket:"t",prompt:"selected",raw:"raw",formatted:"changed"});
  assert.equal(turn.formatted,"fenced");
  assert.throws(()=>W.receive(turn,{ticket:"t",prompt:"selected",raw:"other"}));assert.equal(turn.raw,"raw");
});
test("file and live VBA component icons retain distinct types independently of names and theme",()=>{
  const I=require("../../web/ui/file-icons.js");
  for(const ext of ["MD","js","html","css","json","pdf","ts"])assert.equal(I.kind({kind:"file",name:"Отчёт."+ext}),ext.toLowerCase());
  assert.equal(I.kind({kind:"file",name:"Модуль.cls"}),"vbaClass");assert.equal(I.kind({kind:"file",path:"f.unknown"}),"file");
  assert.equal(I.kind({kind:"file",path:"f.constructor"}),"file");
  assert.deepEqual([1,2,3,100].map(componentType=>I.kind({kind:"vba",name:"Data",componentType})),["module","vbaClass","vbaForm","vbaDocument"]);
});
