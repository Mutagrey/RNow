(function (root, build) {
  const api = build();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowWorkspace = api;
})(globalThis, function () {
  "use strict";
  const textFile = /\.(?:html?|css|[cm]?js|jsx|ts|json|md|txt|csv|bas|cls|frm|xml|yaml|yml|py|sql|ini)$/i;
  const previewFile = /\.(?:html?|css|js)$/i;
  function sections(text) {
    const headings = [];
    let fence, offset = 0;
    for (const line of text.match(/[^\r\n]*(?:\r\n|\r|\n|$)/g)) {
      const marker = /^ {0,3}(`{3,}|~{3,})(.*)/.exec(line);
      if (marker) {
        const run = marker[1];
        if (!fence) fence = run;
        else if (run[0] === fence[0] && run.length >= fence.length && !marker[2].trim()) fence = null;
      } else if (!fence) {
        const m = /^ {0,3}(#{1,6})[ \t]+(.+?)[ \t]*#*[ \t]*(?:\r\n|\n|\r)?$/.exec(line);
        if (m) headings.push({title:m[2], level:m[1].length, start:offset});
      }
      offset += line.length;
    }
    return headings.map((h,i) => ({...h,end:headings.slice(i+1).find(n=>n.level<=h.level)?.start ?? text.length}));
  }
  function excerpt(source, start, end, label) {
    if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end > source.text.length || end <= start)
      throw Error("Выделите текст или раздел.");
    return {kind:"reference", owner:source.owner, name:source.name+" · "+label, path:source.path,
      module:source.module, revision:source.revision, start,end,writable:false,text:source.text.slice(start,end)};
  }
  function draft() {return {message:"", instructions:"", skills:[], sources:[], nextRef:1};}
  function add(d, source) {
    const key = s=>JSON.stringify([s.owner,s.kind,s.name,s.path,s.module,s.sheet,s.address,s.start,s.end,s.mode]);
    const items = d.sources, index = items.findIndex(s=>key(s)===key(source));
    const copy = structuredClone(source);
    copy.ref = index < 0 ? "T"+d.nextRef++ : items[index].ref;
    if(index < 0) items.push(copy); else items[index]=copy;
    return copy;
  }
  function freeze(d,review) {
    const snapshot=structuredClone(d);
    const prompt=review.compose(snapshot.message,snapshot.sources,snapshot.instructions,snapshot.skills);
    return {id:crypto.randomUUID(),time:new Date().toISOString(),message:snapshot.message,prompt,
      sources:snapshot.sources,instructions:snapshot.instructions,skills:snapshot.skills,receipts:{},revisions:{},answers:{}};
  }
  function receive(turn,reply) {
    if(!turn || !turn.ticket || reply.ticket!==turn.ticket || reply.prompt!==turn.prompt)
      throw Error("Ответ относится к другому снимку запроса.");
    for(const key of ["raw","formatted","edited"]){
      if((key==="raw" || reply[key]!==undefined) && (typeof reply[key]!=="string" || reply[key].length>4194304))throw Error("Некорректный ответ.");
    }
    if(turn.raw!==undefined){
      if(turn.raw!==reply.raw)throw Error("Для этого запроса уже сохранён другой ответ.");
      return;
    }
    for(const key of ["raw","formatted","edited"])if(reply[key]!==undefined)turn[key]=reply[key];
  }
  function wikiGraph(notes) {
    const nodes=notes.map(n=>({id:JSON.stringify([n.owner,n.path]),label:(n.path||n.name).split("/").at(-1).replace(/\.md$/i,""),note:n}));
    const edges=[],seen=new Set();
    for(const from of nodes){
      const dir=(from.note.path||"").split("/").slice(0,-1);
      const text=from.note.text.replace(/^ {0,3}(`{3,}|~{3,})[^\n]*\n[\s\S]*?^ {0,3}\1[ \t]*(?=\r?$)/gm,"");
      for(const m of text.matchAll(/\[\[([^\]|#]+)(?:[|#][^\]]*)?\]\]|\[[^\]]*\]\(([^\s)]+\.md)(?:#[^)]*)?\)/gi)){
        let link=(m[1]||m[2]).trim();
        try{link=decodeURIComponent(link);}catch{continue;}
        if(/^(?:[a-z]+:|\/)/i.test(link))continue;
        if(!/\.md$/i.test(link))link+=".md";
        const parts=dir.slice();
        for(const part of link.split("/")){if(part==="..")parts.pop();else if(part!==".")parts.push(part);}
        const siblings=nodes.filter(n=>n.note.owner===from.note.owner);
        let to=siblings.find(n=>n.note.path===parts.join("/"));
        if(!to && !link.includes("/")){
          const matches=siblings.filter(n=>n.label===link.slice(0,-3));
          if(matches.length===1)to=matches[0];
        }
        if(!to)continue;
        const key=JSON.stringify([from.id,to.id]);
        if(!seen.has(key)){seen.add(key);edges.push({from:from.id,to:to.id});}
      }
    }
    return {nodes,edges};
  }
  return {sections,excerpt,draft,add,freeze,receive,wikiGraph,textFile,previewFile};
});
