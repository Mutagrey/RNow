"use strict";
window.RNowWorkspaceReview = function ({record, save, io, refresh, handoff, report, dialog, body, button, el, run}) {
  const $=id=>document.getElementById(id), R=RNowReview;
  let selected, view="request";
  function current(){return record().turns.find(t=>t.id===selected);}
  function buttons(...items){const row=el("div");row.className="ws-buttons";row.append(...items);return row;}
  function open(id,tab) {
    const turn=record().turns.find(t=>t.id===id) || record().turns.at(-1);
    if(!turn)return;
    selected=turn.id;view=tab || (turn.raw===undefined?"request":"parsed");
    $("ws-dock").hidden=false;render();
  }
  function note(text){const p=el("p",text);p.className="ws-muted";return p;}
  function diff(parent,before,after) {
    const box=el("div"),display=v=>typeof v==="string"?v:JSON.stringify(v,null,2);
    RNowTextDiff.render(box,RNowTextDiff.format(display(before),display(after)));parent.append(box);
  }
  function paste(turn,correction=false) {
    dialog(correction?"Исправить копию ответа":"Вставить ответ");
    const field=el("textarea");field.id="ws-paste";field.setAttribute("aria-label","Ответ модели");field.rows=10;
    field.value=correction?(turn.edited??turn.raw):"";body.append(field);
    body.append(button("Сохранить и разобрать",async()=>{
      if(!field.value.trim() || field.value.length>R.maxText)throw Error("Введите ответ длиной до 4 Ми символов.");
      if(correction)turn.edited=field.value;else turn.raw=field.value;
      await save();$("panel").close();open(turn.id,"parsed");
    }));field.focus();
  }
  async function apply(turn,actions) {
    try{
      await R.apply(turn,actions.map(a=>a.id),io,save);
      report("Выбранные изменения применены.");
    }catch(error){
      if(/конфликт|изменил|изменилась/i.test(error.message)){
        dialog("Источник изменился");
        for(const ref of new Set(actions.map(a=>a.target))){
          const s=turn.sources.find(v=>v.ref===ref),now=await io.read(s);
          body.append(el("strong",s.name));diff(body,s.values??s.text??"",now.value);
        }
        body.append(note("Сравните исходный снимок с текущим содержимым и соберите новый запрос."));
      }
      throw error;
    }finally{await refresh(turn);render();}
  }
  function questions(parent,turn,list){
    if(!list.length)return;
    const values=[];
    for(const q of list){
      const label=el("label",q.label),field=el(q.kind==="text"?"textarea":"select");
      if(q.kind!=="text"){field.multiple=q.kind==="multiple";for(const o of q.options)field.append(new Option(o,o));}
      field.setAttribute("aria-label",q.label);label.append(field);parent.append(label);
      values.push(()=>[q.label,field.multiple?[...field.selectedOptions].map(o=>o.value).join(", "):field.value]);
    }
    parent.append(button("В следующую задачу",async()=>{
      record().draft.message=values.map(fn=>fn()).filter(([,v])=>v).map(([q,v])=>q+" — "+v).join("\n");
      $("ws-message").value=record().draft.message;await save();
    }));
  }
  function render() {
    const state=record(),turn=current(),out=$("ws-review");
    $("ws-open-dock").hidden=!state.turns.length;
    if(!turn){$("ws-dock").hidden=true;return;}
    $("ws-history").replaceChildren(...state.turns.map((t,i)=>new Option((i+1)+" · "+t.message.slice(0,42),t.id,false,t.id===selected)));
    const controls=buttons();
    for(const [key,label] of [["request","Запрос"],["raw","Исходный ответ"],["parsed","Предложения"]]){
      if(key!=="request" && turn.raw===undefined)continue;
      const b=button(label,()=>{view=key;render();});b.setAttribute("aria-pressed",String(key===view));controls.append(b);
    }
    out.replaceChildren(controls);
    if(view==="request"){
      const copy=button("Копировать запрос",async()=>{
        try{await navigator.clipboard.writeText(turn.prompt);report("Запрос скопирован.");}
        catch{dialog("Скопировать запрос");const text=el("textarea");text.value=turn.prompt;text.readOnly=true;text.rows=12;body.append(text);text.select();}
      });
      out.append(buttons(copy,...(turn.raw===undefined?[button("В веб-чат",()=>handoff(turn)),button("Вставить ответ",()=>paste(turn))]:[])));
      for(const f of R.attachments(turn.sources)){
        const link=el("a","Сохранить "+f.filename);link.download=f.filename;link.href="data:application/octet-stream;base64,"+f.base64;out.append(link,el("br"));
      }
      out.append(el("pre",turn.prompt));return;
    }
    if(view==="raw"){out.append(el("pre",turn.raw));return;}
    let parsed;
    try {parsed=R.parse(turn.edited??turn.formatted??turn.raw,turn.sources);}
    catch(e){out.append(el("pre",turn.edited??turn.raw),note(e.message),button("Исправить копию",()=>paste(turn,true)));return;}
    if(parsed.prose)out.append(el("p",parsed.prose));
    if(!parsed.actions.length && !parsed.questions.length)out.append(note("Ответ не содержит правок или вопросов."));
    const choices=[];
    for(const action of parsed.actions){
      const s=turn.sources.find(v=>v.ref===action.target), card=el("div"),box=el("input");
      card.className="ws-card";card.dataset.action=action.id;box.type="checkbox";box.setAttribute("aria-label",action.label);
      const status=turn.receipts[action.id]?.state, heading=el("label");heading.append(box,document.createTextNode(" "+action.label));card.append(heading,el("p",s.name));
      const after=R.result(s,[action]);
      if(s.kind==="plugin")for(const [path,text] of Object.entries(after)){card.append(el("strong",path));diff(card,"",text);}
      else diff(card,s.values??s.text??"",after);
      box.disabled=["applied","unknown","writing"].includes(status);
      if(status==="applied")card.append(note("Применено"));
      else if(status==="unknown"||status==="writing")card.append(button("Сверить запись",async()=>{await R.reconcile(turn,s.ref,io,save);await refresh(turn);render();}));
      else {card.append(button("Применить",()=>apply(turn,[action])));choices.push([box,action]);}
      out.append(card);
    }
    if(choices.length>1)out.append(buttons(button("Применить выбранные",()=>apply(turn,choices.filter(([b])=>b.checked).map(([,a])=>a))),
      button("Применить все",()=>apply(turn,choices.map(([,a])=>a)))));
    questions(out,turn,parsed.questions);
  }
  $("ws-history").onchange=e=>open(e.target.value);
  $("ws-close-dock").onclick=()=>{$("ws-dock").hidden=true;};
  $("ws-open-dock").onclick=run(()=>open(selected));
  return {open,render,reset(){selected=null;render();}};
};
