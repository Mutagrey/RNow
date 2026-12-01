(function (root, build) {
  const api = build();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.RNowReview = api;
})(globalThis, function () {
  "use strict";
  const maxText = 4 * 1024 * 1024;
  const format = [
    "Добавьте пояснение и один блок ```rnow-review с JSON, затем закройте его строкой ```.",
    '{"schemaVersion":1,"questions":[],"actions":[]}',
    'Вопрос: {"id":"q1","label":"…","kind":"text|single|multiple","options":["…"]}. Для text опустите options.',
    'Правка: {"id":"a1","label":"…","kind":"replace|insertBefore|insertAfter","target":"T1","anchor":"точная уникальная цитата","text":"…"}.',
    'Новый файл: kind="create", target, text. Диапазон: kind="cells", target, values (матрица исходного размера).',
    'Проект плагина: {"id":"a1","label":"Создать черновик","kind":"plugin.create","target":"T1","files":{"plugin.json":"…","index.html":"…"}}. Имя и разрешённые версии задаёт цель. Передайте полные тексты файлов. Черновик активирует пользователь.',
    "Используйте только перечисленные идентификаторы целей. Для текста, PDF и других материалов без права записи предлагайте пояснения или вопросы."
  ].join("\n");
  function assert(ok, message) { if (!ok) throw Error(message); }
  function fields(obj, names) {
    assert(obj && typeof obj === "object" && !Array.isArray(obj) && Object.keys(obj).every(k => names.includes(k)), "Неизвестные поля или неверный тип объекта.");
  }
  const string = (v, n = maxText) => typeof v === "string" && v.length <= n;
  function compose(message, sources, instructions = "", skills = []) {
    assert(string(message) && message.trim(), "Введите сообщение.");
    const refs = new Set();
    const context = sources.map(s => {
      assert(/^T[1-9]\d*$/.test(s.ref) && !refs.has(s.ref), "Повтор идентификатора контекста."); refs.add(s.ref);
      const info = {target:s.ref, name:s.name, kind:s.kind, editable:!!s.writable};
      if (s.mode === "bundle") return {...info,attachment:s.filename};
      if (s.mode === "original") return {...info, attachment:s.filename || s.name};
      if (s.kind === "range") return {...info, values:s.values};
      if (s.kind === "plugin") return {...info,versions:s.versions};
      if (s.kind === "new") return info;
      return {...info, text:s.text};
    });
    const prompt = [instructions, ...skills, format, "Контекст\n" + JSON.stringify(context,null,2), "Сообщение\n" + message].filter(Boolean).join("\n\n");
    assert(prompt.length <= maxText, "Сообщение превышает 4 Ми символов. Выберите меньше контекста или приложите файл.");
    return prompt;
  }
  function attachments(sources) {
    const files=sources.filter(s=>s.mode==="original");
    for(const group of new Set(sources.filter(s=>s.mode==="bundle").map(s=>s.group))) {
      const parts=sources.filter(s=>s.group===group);
      const plain=JSON.stringify(parts.map(s=>({target:s.ref,name:s.name,text:s.text})),null,2);
      const bytes=new TextEncoder().encode(plain);
      assert(bytes.length<=8*1024*1024,"Объединённое вложение превышает 8 МиБ.");
      const chunks=[];for(let i=0;i<bytes.length;i+=16384)chunks.push(String.fromCharCode(...bytes.subarray(i,i+16384)));
      files.push({filename:parts[0].filename,mime:"application/json",plain,base64:btoa(chunks.join(""))});
    }
    return files;
  }
  function parse(raw, sources) {
    assert(string(raw), "Ответ превышает 4 Ми символов.");
    const lines = raw.split(/\r\n|\n|\r/);
    const starts = lines.flatMap((l,i) => /^ {0,3}```rnow-review[ \t]*$/.test(l) ? [i] : []);
    assert(starts.length === 1,"Нужен ровно один блок rnow-review.");
    const start = starts[0], end = lines.findIndex((l,i) => i > start && /^ {0,3}```[ \t]*$/.test(l));
    assert(end > start,"Не найдена закрывающая строка блока.");
    const data = JSON.parse(lines.slice(start+1,end).join("\n"));
    fields(data,["schemaVersion","questions","actions"]);
    assert(data.schemaVersion === 1 && Array.isArray(data.questions) && Array.isArray(data.actions) &&
      data.questions.length <= 64 && data.actions.length <= 128,"Проверьте schemaVersion, questions и actions.");
    const ids = new Set();
    function common(item) {
      assert(item && typeof item.id === "string" && /^[a-zA-Z][\w-]{0,63}$/.test(item.id) && !ids.has(item.id) && !Object.hasOwn(Object.prototype,item.id) && item.id!=="prototype", "Недопустимый или повторный id.");
      ids.add(item.id); assert(string(item.label,500) && item.label.trim(), "Добавьте название вопроса или правки.");
    }
    for (const q of data.questions) {
      common(q); fields(q,["id","kind","label","options"]);
      if (q.kind === "text") assert(q.options === undefined,"Для текста варианты не нужны.");
      else assert(["single","multiple"].includes(q.kind) && Array.isArray(q.options) && q.options.length >= 2 && q.options.length <= 32 &&
        q.options.every(o=>string(o,500) && o.trim()) && new Set(q.options).size === q.options.length,"Проверьте тип вопроса и варианты ответа.");
    }
    for (const a of data.actions) {
      common(a);
      const s = sources.find(v => v.ref === a.target);
      assert(s?.writable && s.mode !== "original","Цель не разрешена: " + String(a.target));
      const base = ["id","kind","label","target"];
      if (a.kind === "plugin.create") {
        fields(a,[...base,"files"]);
        assert(s.kind==="plugin" && a.files && !Array.isArray(a.files) && typeof a.files==="object","Требуется заранее выбранный новый плагин.");
        const project = typeof module==="object" && module.exports ? require("../plugins/studio/project.js") : globalThis.RNowProject;
        const manifest=project.manifest(a.files,s.versions);
        assert(manifest.name===s.name,"Имя в plugin.json должно совпадать с выбранным названием.");
      } else if (a.kind === "cells") {
        fields(a,[...base,"values"]);
        assert(s.kind === "range" && Array.isArray(a.values) && a.values.length === s.values.length &&
          a.values.every((row,r) => Array.isArray(row) && row.length === s.values[r].length && row.every(v =>
            v === null || typeof v === "boolean" || Number.isFinite(v) && (!Number.isInteger(v) || Number.isSafeInteger(v)) || string(v,32767))),"Размер или значения диапазона неверны.");
      } else if (a.kind === "create") {
        fields(a,[...base,"text"]); assert(s.kind === "new" && string(a.text),"Выберите разрешённый новый файл.");
      } else {
        fields(a,[...base,"anchor","text"]);
        assert(["replace","insertBefore","insertAfter"].includes(a.kind) && ["vba","file"].includes(s.kind) &&
          string(a.anchor) && a.anchor && string(a.text),"Неизвестная текстовая правка.");
        result(s,[a]);
      }
    }
    return {prose:[...lines.slice(0,start),...lines.slice(end+1)].join("\n").trim(),questions:data.questions,actions:data.actions};
  }
  function span(before,a) {
    // Accept LF quotes from a model while preserving mixed EOL outside the edited span.
    const anchor = a.anchor.replace(/\r\n?/g,"\n");
    const normalized = before.replace(/\r\n?/g,"\n"), at = normalized.indexOf(anchor);
    assert(at >= 0 && normalized.indexOf(anchor,at+1) < 0,"Для «"+a.label+"» нужна единственная точная цитата.");
    function original(pos) {
      let i=0;
      for (let n=0;n<pos;n++,i++) if (before[i]==="\r" && before[i+1]==="\n") i++;
      return i;
    }
    const left=original(at), right=original(at+anchor.length), eol=before.slice(left,right).match(/\r\n|\n|\r/)?.[0] || before.match(/\r\n|\n|\r/)?.[0] || "\n";
    return {left:a.kind==="insertAfter"?right:left,right:a.kind==="insertBefore"?left:right,text:a.text.replace(/\r\n?|\n/g,eol)};
  }
  function result(source, actions) {
    if (!actions.length) return source.kind === "range" ? source.values : source.text ?? "";
    if (["new","range","plugin"].includes(source.kind)) {
      assert(actions.length === 1,"Выберите одно изменение для этого диапазона или нового файла.");
      return source.kind === "plugin" ? actions[0].files : source.kind === "new" ? actions[0].text : actions[0].values;
    }
    const spans = actions.map(a=>span(source.text,a)).sort((a,b)=>a.left-b.left || a.right-b.right);
    let cursor=0, previous, out="";
    for (const s of spans) {
      assert(s.left>=cursor && previous?.left!==s.left,"Выбранные правки пересекаются.");
      out+=source.text.slice(cursor,s.left)+s.text; cursor=s.right; previous=s;
    }
    const next=out+source.text.slice(cursor);
    if(source.kind==="file" && /\.(bas|frm|cls)$/i.test(source.path||"")){
      const attrs=v=>v.split(/\r\n|\n|\r/).filter(l=>/^\s*Attribute\s/i.test(l)).join("\n");
      assert(attrs(next)===attrs(source.text),"Экспортированные атрибуты компонента должны сохраниться.");
      if(/\.(frm|cls)$/i.test(source.path)){
        const header=v=>v.split(/^Attribute VB_Name\s*=/im)[0];
        if(/^VERSION /i.test(source.text))assert(header(source.text)===header(next),"Сохраните заголовок и описание дизайнера.");
      }
    }
    return next;
  }
  async function apply(turn, ids, io, persist) {
    const review=parse(turn.edited ?? turn.formatted ?? turn.raw,turn.sources), eligible = new Set(ids);
    const groups=[];
    for (const s of turn.sources) {
      const all=review.actions.filter(a=>a.target===s.ref);
      const applied=all.filter(a=>turn.receipts[a.id]?.state==="applied");
      const chosen=all.filter(a=>eligible.has(a.id) && !applied.includes(a));
      if (!chosen.length) continue;
      assert(!all.some(a=>["writing","unknown"].includes(turn.receipts[a.id]?.state)), "Сначала сверьте результат предыдущей записи.");
      const after=result(s,[...applied,...chosen]), before=result(s,applied);
      const revision=turn.revisions[s.ref] ?? s.revision;
      const current=await io.read(s);
      assert(current.revision===revision && (["new","plugin"].includes(s.kind) && !applied.length ? revision==="missing" : JSON.stringify(current.value)===JSON.stringify(before)),
        "Конфликт: "+s.name+" изменён. Нужен новый снимок.");
      await io.preflight?.(s,after,revision);
      groups.push({s,chosen,after,revision});
    }
    // Check the complete set before the first write. Each provider repeats CAS at commit.
    for (const {s,chosen,after,revision} of groups) {
      const mark=(state,message="")=>{for(const a of chosen)turn.receipts[a.id]={state,message};};
      mark("writing"); await persist(); // An interrupted write remains blocked across restart.
      let written;
      try { written=await io.write(s,after,revision); }
      catch(e) {
        const unchanged=/^(CONFLICT|CANCELLED|ACCESS_DENIED|WRITE_DISABLED|INVALID_PARAMS|CLOSED|READ_ONLY)$/.test(e.code || "");
        mark(unchanged?"rejected":"unknown",e.message); await persist(); throw e;
      }
      turn.revisions[s.ref]=written.revision; mark("applied"); await persist();
    }
  }
  async function reconcile(turn,target,io,persist) {
    const source=turn.sources.find(s=>s.ref===target);
    const actions=parse(turn.edited??turn.formatted??turn.raw,turn.sources).actions.filter(a=>a.target===target);
    const confirmed=actions.filter(a=>turn.receipts[a.id]?.state==="applied");
    const pending=actions.filter(a=>["writing","unknown"].includes(turn.receipts[a.id]?.state));
    assert(pending.length,"Нет неопределённой записи.");
    const current=await io.read(source);
    const same=v=>JSON.stringify(v)===JSON.stringify(current.value);
    let state;
    if(same(result(source,[...confirmed,...pending]))) state="applied";
    else if(current.revision===(turn.revisions[target]??source.revision)) state="rejected";
    else throw Error("Текущее содержимое отличается от обеих версий. Прикрепите новый снимок.");
    for(const a of pending) turn.receipts[a.id]={state,message:"Сверено вручную"};
    turn.revisions[target]=current.revision; await persist();
  }
  return {compose,attachments,parse,result,apply,reconcile,maxText,format};
});
