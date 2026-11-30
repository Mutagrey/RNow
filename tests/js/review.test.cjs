const test=require("node:test"),assert=require("node:assert/strict");
const review=require("../../web/plugins/web-chat/review.js"),P=require("../../web/plugins/studio/project.js");
const Chat=require("../../web/plugins/web-chat/service.js");
const src=(ref,text,kind="file")=>({ref,kind,name:ref,text,revision:"r0",writable:true});
const action=(id,target,anchor,text)=>({id,target,label:id,kind:"replace",anchor,text});
const wrap=(actions=[],questions=[])=>"  Объяснение\n\n```rnow-review\n"+JSON.stringify({schemaVersion:1,actions,questions})+"\n```\n  ";
const turn=(sources,actions)=>({sources,raw:wrap(actions),receipts:{},revisions:{}});
test("manual context includes only the chosen snapshots and original filenames",()=>{
  const prompt=review.compose("Проверить",[src("T1","\uFEFF\n  проект"),{ref:"T2",kind:"reference",name:"файл.pdf",mode:"original",base64:"private-binary"}],"system",["skill"]);
  assert.match(prompt,/skill/);assert.match(prompt,/файл.pdf/);assert.doesNotMatch(prompt,/private-binary|revision|binding/);
  assert.throws(()=>review.compose("x",[src("T1","x"),src("T1","y")]));assert.throws(()=>review.compose("x".repeat(review.maxText),[]));
});
test("strict envelope, questions, target grants and anchor uniqueness",()=>{
  const sources=[src("T1","a a"),{...src("T2","z"),writable:false}];
  const q={id:"q",label:"Which?",kind:"single",options:["A","B"]};
  assert.equal(review.parse(wrap([],[q]),sources).questions.length,1);
  for(const raw of ["raw",wrap()+wrap(),wrap([action("a","T1","a","x")]),wrap([action("a","T2","z","x")]),
    wrap([{id:"a",label:"bad",kind:"execute",target:"T1"}]),wrap([],[{...q,options:["a","a"]}]),
    wrap([],[{...q,handler:"evil"}]),wrap().replace('"schemaVersion":1','"schemaVersion":2')])assert.throws(()=>review.parse(raw,sources));
});
test("one selected edit, reopen, then other disjoint edits in one module preserving mixed EOL",async()=>{
  const s=src("T1","line1\r\nline2\nline3\r\n","vba");
  let t=turn([s],[action("a","T1","line1","A"),action("b","T1","line2","B"),action("c","T1","line3","C")]);
  let current={value:s.text,revision:"r0"},writes=0,stored;
  const io={read:async()=>current,write:async(_,value,r)=>{assert.equal(r,current.revision);return current={value,revision:"r"+ ++writes};}};
  const save=async()=>{stored=structuredClone(t);};
  await review.apply(t,["b"],io,save);t=stored;
  assert.equal(current.value,"line1\r\nB\nline3\r\n");assert.deepEqual(Object.keys(t.receipts),["b"]);assert.equal(review.parse(t.raw,t.sources).actions.length,3);
  await review.apply(t,["a","b","c"],io,save);assert.equal(writes,2);assert.equal(current.value,"A\r\nB\nC\r\n");
  assert.equal(review.result(src("T1","a\r\nb\n"),[action("a","T1","a\nb","x\ny")]),"x\r\ny\n");
});
test("whole batch preflight rejects a late target conflict or overlap before writing",async()=>{
  const t=turn([src("T1","aa"),src("T2","bb")],[action("a","T1","aa","A"),action("b","T2","bb","B")]);let writes=0;
  await assert.rejects(review.apply(t,["a","b"],{read:async s=>({value:s.text,revision:s.ref==="T2"?"other":"r0"}),write:()=>writes++},async()=>{}),/Конфликт/);
  assert.equal(writes,0);
  assert.throws(()=>review.result(src("T1","abcd"),[action("a","T1","abc","A"),action("b","T1","bcd","B")]),/пересекаются/);
});
test("uncertain second write survives restart and can only be reconciled by rereading",async()=>{
  const t=turn([src("T1","aa"),src("T2","bb")],[action("a","T1","aa","A"),action("b","T2","bb","B")]);
  const data={T1:{value:"aa",revision:"r0"},T2:{value:"bb",revision:"r0"}};let writes=0;
  const io={read:async s=>data[s.ref],write:async(s,value)=>{writes++;data[s.ref]={value,revision:"r1"};if(s.ref==="T2")throw Error("lost reply");return data[s.ref];}};
  await assert.rejects(review.apply(t,["a","b"],io,async()=>{}));assert.equal(t.receipts.a.state,"applied");assert.equal(t.receipts.b.state,"unknown");
  await assert.rejects(review.apply(t,["a","b"],io,async()=>{}));await review.reconcile(t,"T2",io,async()=>{});
  assert.equal(t.receipts.b.state,"applied");assert.equal(writes,2);
});
test("failed durable intent prevents mutation; range, create and plugin draft validation",async()=>{
  const s={ref:"T1",kind:"range",values:[[false,0]],name:"A1:B1",writable:true,revision:"r0"};
  const a={id:"a",kind:"cells",target:"T1",label:"cells",values:[[null,"=literal"]]};
  let writes=0;await assert.rejects(review.apply(turn([s],[a]),["a"],{read:async()=>({value:s.values,revision:"r0"}),write:()=>writes++},async()=>{throw Error("CAS");}));
  assert.equal(writes,0);assert.throws(()=>review.parse(wrap([{...a,values:[[1]]}]),[s]));
  const plugin={ref:"T2",name:"Заметки",kind:"plugin",writable:true,revision:"missing",versions:{"pdf-lib":"1.17.1"}};
  const create={id:"p",kind:"plugin.create",label:"Черновик",target:"T2",files:P.fresh("Заметки").draft};
  assert.deepEqual(review.result(plugin,review.parse(wrap([create]),[plugin]).actions),create.files);
  assert.throws(()=>review.parse(wrap([{...create,files:{...create.files,"../escape":"x"}}]),[plugin]));
  const invalid=structuredClone(create);const m=JSON.parse(invalid.files["plugin.json"]);m.dependencies={"pdf-lib":"latest"};invalid.files["plugin.json"]=JSON.stringify(m);
  assert.throws(()=>review.parse(wrap([invalid]),[plugin]));
  assert.throws(()=>review.parse(wrap([{...create,target:"T1"}]),[s]));
  const newFile={...plugin,ref:"T3",kind:"new"};assert.equal(review.parse(wrap([{id:"f",kind:"create",target:"T3",label:"f",text:"привет"}]),[newFile]).actions.length,1);
});
test("URL keeps path and search, rejects credentials and arbitrary schemes",()=>{
  assert.equal(Chat.address("https://chat.example/a/b?x=1"),"https://chat.example/a/b?x=1");
  for(const u of ["http://example.com","file:///tmp/chat","https://a:b@example.com","data:text/html,test"])assert.throws(()=>Chat.address(u));
});
test("sent context and original reply are immutable, deduplicated, verified on reopen; a stale catalog write cannot replace them",async()=>{
  const Journal=require("../../web/plugins/web-chat/history.js"),records=new Map();let version=0;
  const store={load:async k=>structuredClone(records.get(k)),save:async(k,value,expected)=>{
    if((records.get(k)?.revision??"missing")!==expected)throw Object.assign(Error("conflict"),{code:"CONFLICT"});
    const revision="r"+ ++version;records.set(k,{value:structuredClone(value),revision});return revision;
  }};
  const j=Journal.create(store),t={id:"test",prompt:"\n текст\n",raw:" original ",sources:[],receipts:{}},data={schemaVersion:1,turns:[t]};
  let rev=await j.save("chat",data,"missing");assert.equal(records.size,3);
  t.receipts.a={state:"applied"};rev=await j.save("chat",data,rev);assert.equal(records.size,3);
  t.edited="правка";rev=await j.save("chat",data,rev);
  const restored=await Journal.create(store).load("chat");assert.equal(restored.value.turns[0].raw," original ");assert.equal(restored.value.turns[0].edited,"правка");
  await assert.rejects(j.save("chat",data,"missing"),{code:"CONFLICT"});
  const hash=records.get("chat").value.turns[0].snapshots.sent;records.get("snapshots/"+hash+".json").value.data.prompt="changed";
  await assert.rejects(j.load("chat"),/Повреждён/);
});
test("combined original carries full Unicode text and target references without duplicating the prompt",()=>{
  const s={...src("T12","Форма\n🙂\n"),mode:"bundle",group:"project1",filename:"Книга.json"};
  assert(!review.compose("проверь",[s]).includes("Форма"));const [file]=review.attachments([s]);
  assert.deepEqual(JSON.parse(Buffer.from(file.base64,"base64").toString("utf8")),[{target:"T12",name:"T12",text:s.text}]);
});
test("all selected source permissions are checked before the first commit",async()=>{
  const t=turn([src("T1","left"),src("T2","right")],[action("a","T1","left","A"),action("b","T2","right","B")]);
  const seen=[];let writes=0;
  const io={read:async s=>({value:s.text,revision:"r0"}),preflight:async s=>{seen.push(s.ref);if(s.ref==="T2")throw Error("protected");},write:()=>writes++};
  await assert.rejects(review.apply(t,["a","b"],io,async()=>{}),/protected/);assert.deepEqual(seen,["T1","T2"]);assert.equal(writes,0);
});
