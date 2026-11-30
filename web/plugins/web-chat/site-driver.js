function chatControls(request) {
  "use strict";
  const fail = code => ({ok:false,code});
  if (location.origin !== request.origin) return fail("ORIGIN_CHANGED");
  const key = Symbol.for("rnow.review.site.v2");
  const state = window[key] ||= {profile:{}, page:crypto.randomUUID(), pick:null, selected:null, draft:null, run:null, capture:null};
  const roles = ["composer","send","assistant","user","busy","done","thread","new","select","model","upload","edit","editComposer","editSubmit","stop"];
  const many = role => state.profile[role] ? [...document.querySelectorAll(state.profile[role])] : [];
  const visible = el => el && !!el.getClientRects().length && getComputedStyle(el).visibility !== "hidden";
  const control = role => {const matches=many(role).filter(visible); return matches.length===1 ? matches[0] : null;};
  const editable = el => el instanceof HTMLTextAreaElement || el?.isContentEditable ||
    (el instanceof HTMLInputElement && el.type==="text");
  const sensitive = el => !!el?.closest('input[type=password],[autocomplete*=password],[autocomplete=one-time-code]');
  function appropriate(el,role) {
    if (!el || sensitive(el) || el===document.body || el===document.documentElement) return false;
    if (role==="composer" || role==="editComposer") return editable(el);
    if (role==="upload") return el.matches('input[type=file]');
    if (role==="model") return el.matches("select");
    if (["assistant","user","thread","busy","done"].includes(role))
      return !editable(el) && !el.matches("input,textarea,select") && !el.querySelector('input[type=password]');
    return !el.matches('input:not([type=button]):not([type=submit]),textarea');
  }
  function selector(el,role) {
    const repeat=["assistant","user","select","edit","done"].includes(role);
    const esc=CSS.escape, tag=el.localName;
    const candidates=[];
    if(role==="thread" && ["true","page"].includes(el.getAttribute("aria-current")))candidates.push(tag+"[aria-current="+esc(el.getAttribute("aria-current"))+"]");
    for (const a of el.attributes) if (/^(?:data-(?:role|chat-message|message-author-role|testid|kind)|aria-label|role|name)$/.test(a.name) && a.value.length<100)
      candidates.push(tag+"["+a.name+"="+esc(a.value)+"]");
    const classes=[...el.classList].filter(c=>c.length<72);
    if(classes.length)candidates.push(tag+classes.map(c=>"."+esc(c)).join(""));
    if(el.id)candidates[repeat?"push":"unshift"]("#"+esc(el.id));
    for(const c of candidates) if(repeat || document.querySelectorAll(c).length===1)return c;
    let item=el,path=tag;
    while(item.parentElement && item.parentElement!==document.documentElement) {
      const p=item.parentElement;
      if(p.id && repeat && p.children.length && [...p.children].filter(n=>n.localName===item.localName).every(n=>appropriate(n,role)))
        return "#"+esc(p.id)+" > "+path;
      const i=[...p.children].filter(n=>n.localName===item.localName).indexOf(item)+1;
      path=(p.id?"#"+esc(p.id):p.localName)+" > "+path.replace(/^[^ >]+/,v=>v+":nth-of-type("+i+")");
      if(document.querySelectorAll(path).length===1)return path;
      item=p;
    }
    return path;
  }
  function clearPick() { state.pick?.abort(); state.pick=null; }
  function choose(role) {
    clearPick(); state.selected=null;
    if (!roles.includes(role)) return fail("UNKNOWN_ROLE");
    const scope=state.pick=new AbortController(); const options={capture:true,signal:scope.signal};
    const badge=document.createElement("div");
    badge.textContent="RNow · "+role+" · Esc"; badge.style.cssText="position:fixed;top:8px;left:8px;background:#173c34;color:white;padding:8px 12px;border-radius:6px;z-index:2147483647;pointer-events:none;font:14px system-ui";
    document.documentElement.append(badge);
    let highlighted,prev;
    function reset() {if(highlighted)highlighted.style.outline=prev;highlighted=null;}
    function candidate(e) {
      const el=e.target;
      if (role==="upload" && el.closest("label")?.control?.type==="file") return el.closest("label").control;
      if(["send","editSubmit","new","stop","edit","select"].includes(role))return el.closest('button,a,[role=button]')||el;
      if(role==="composer"||role==="editComposer")return el.closest('textarea,input,[contenteditable=true]')||el;
      return el;
    }
    scope.signal.addEventListener("abort",()=>{reset();badge.remove();},{once:true});
    document.addEventListener("pointerover",e=>{reset();const el=candidate(e);if(appropriate(el,role)){highlighted=el;prev=el.style.outline;el.style.outline="2px solid #07836d";}},options);
    document.addEventListener("click",e=>{e.preventDefault();e.stopImmediatePropagation();const el=candidate(e);
      if(!appropriate(el,role))return;
      state.selected={role,selector:selector(el,role)};clearPick();
    },options);
    document.addEventListener("keydown",e=>{if(e.key==="Escape"){state.selected={cancelled:true};clearPick();}},options);
    return {ok:true};
  }
  function textOf(el, markdown=false) {
    if (!el || !appropriate(el,"assistant")) return "";
    if (el.tagName==="PRE") {
      if(markdown && el.querySelector("code.language-rnow-review,code[data-language=rnow-review]"))
        return "```rnow-review\n"+el.textContent+(el.textContent.endsWith("\n")?"":"\n")+"```";
      return el.textContent;
    }
    if (!el.children.length) return el.textContent;
    // Preserve preformatted blocks and DOM text, including leading and trailing whitespace.
    let out="";
    for(const node of el.childNodes) {
      if(node.nodeType===3){out+=node.nodeValue;continue;}
      if(node.nodeType!==1 || node.matches("script,style,button,input,textarea,[aria-hidden=true]"))continue;
      if(node.tagName==="BR"){out+="\n";continue;}
      const block=/^(P|DIV|PRE|LI|SECTION|H[1-6])$/.test(node.tagName);
      if(block && out && !out.endsWith("\n"))out+="\n";
      out+=textOf(node,markdown);
      if(block && node.nextSibling && !out.endsWith("\n"))out+="\n";
    }
    return out;
  }
  function thread() {
    const item=control("thread");
    const marker=item && appropriate(item,"thread") && (item.getAttribute("href") || item.getAttribute("data-id") || textOf(item));
    return JSON.stringify([location.href,marker || ""]);
  }
  const session=thread();
  if(request.session && request.session!==session)return fail("STALE_SESSION");
  const ok=(extra={})=>({ok:true,...extra});
  const click=el=>{if(!el || !visible(el) || el.disabled || el.getAttribute("aria-disabled")==="true")return fail("CONTROL_UNAVAILABLE");el.click();return ok();};
  const messages=role=>many(role).filter(el=>appropriate(el,role) && visible(el));
  function status() {
    const assistant=messages("assistant"),users=messages("user"),last=assistant.at(-1);
    const indicator=control("busy"),busy=!!indicator && !indicator.disabled,done=!!many("done").filter(visible).at(-1);
    const run=state.run;
    const matched=!!run && !!users.length && textOf(users.at(-1))===run.sent;
    const editor=control(state.editing && state.profile.editComposer?"editComposer":"composer");
    const send=control(state.editing && state.profile.editSubmit?"editSubmit":"send");
    if(run && busy)run.sawBusy=true;
    const fresh=!!(run && last && (assistant.length>run.count || textOf(last)!==run.before));
    return {session,page:state.page,url:location.href,threadMapped:!!control("thread"),ready:appropriate(editor,"composer") && !!send,latestRun:matched?run.id:null,
      users:users.length,assistants:assistant.length,busy,fresh,complete:fresh && matched && !busy && (run.sawBusy || (done && (many("done").filter(visible).length>run.doneCount || (many("done").filter(visible).at(-1)!==run.lastDone && last.contains(many("done").filter(visible).at(-1)))))),
      last,models:[...(control("model")?.options||[])].map(o=>o.value),sessions:many("select").filter(visible).map(el=>textOf(el))};
  }
  function fill(el,value) {
    if(!appropriate(el,"composer"))return false;
    if(el.isContentEditable){el.textContent=value;}
    else {
      const proto=el instanceof HTMLTextAreaElement?HTMLTextAreaElement.prototype:HTMLInputElement.prototype;
      Object.getOwnPropertyDescriptor(proto,"value").set.call(el,value);
    }
    el.dispatchEvent(new InputEvent("input",{bubbles:true,inputType:"insertText",data:null}));
    return true;
  }
  try {
    const data=()=>JSON.parse(request.value || "{}");
    switch(request.action) {
      case "profile": {
        const p=data();if(!p || Array.isArray(p) || typeof p!=="object")return fail("BAD_PROFILE");
        for(const [role,v] of Object.entries(p)) {
          if(!roles.includes(role) || typeof v!=="string" || !v || v.length>512)return fail("BAD_PROFILE");
          document.querySelector(v);
        }
        state.profile=p;return ok();
      }
      case "pick": return choose(request.value);
      case "picked": return ok({selection:state.selected});
      case "cancelPick": clearPick();return ok();
      case "state": {const {last,...info}=status();return ok(info);}
      case "new": case "stop": return click(control(request.action));
      case "edit": {
        if(!request.value || status().latestRun!==request.value)return fail("STALE_SESSION");
        const r=click(many("edit").filter(visible).at(-1));if(r.ok)state.editing=true;return r;
      }
      case "select": {const matches=many("select").filter(el=>visible(el) && textOf(el)===request.value);return click(matches.length===1 && matches[0]);}
      case "model": {
        const el=control("model");if(!el || ![...el.options].some(o=>o.value===request.value))return fail("CONTROL_UNAVAILABLE");
        el.value=request.value;el.dispatchEvent(new Event("change",{bubbles:true}));return ok();
      }
      case "begin": {
        const {id,length}=data();if(typeof id!=="string" || !Number.isSafeInteger(length) || length<0 || length>12*1024*1024)return fail("LIMIT_EXCEEDED");
        state.draft={id,length,text:""};return ok();
      }
      case "part": {
        const {id,offset,text}=data(),d=state.draft;
        if(!d || d.id!==id || d.text.length!==offset || typeof text!=="string" || d.text.length+text.length>d.length)return fail("STALE_CURSOR");
        d.text+=text;return ok();
      }
      case "upload": {
        const {id,name,type,batch,index,total}=data(),d=state.draft;
        if(!d || d.id!==id || d.text.length!==d.length)return fail("STALE_CURSOR");
        const inputs=many("upload");if(inputs.length!==1 || inputs[0].type!=="file")return fail("MANUAL_UPLOAD");
        const input=inputs[0];
        if(!Number.isInteger(total)||total<1||total>32 || (total>1&&!input.multiple))return fail("MANUAL_UPLOAD");
        if(index===0)state.uploads={batch,total,files:[]};
        const pending=state.uploads;
        if(!pending || batch!==pending.batch || total!==pending.total || index!==pending.files.length)return fail("STALE_CURSOR");
        const bytes=Uint8Array.from(atob(d.text),c=>c.charCodeAt(0));state.draft=null;
        pending.files.push(new File([bytes],name,{type}));
        if(pending.files.length===total){
          const dt=new DataTransfer();for(const file of pending.files)dt.items.add(file);
          input.files=dt.files;state.uploads=null;
          input.dispatchEvent(new Event("input",{bubbles:true}));input.dispatchEvent(new Event("change",{bubbles:true}));
        }
        return ok();
      }
      case "submit": {
        const d=state.draft,info=status(),editor=control(state.editing && state.profile.editComposer?"editComposer":"composer");
        const submit=control(state.editing && state.profile.editSubmit?"editSubmit":"send");
        if(!request.session || !d || d.id!==request.value || d.text.length!==d.length || !d.text || info.busy || !fill(editor,d.text))return fail("CONTROL_UNAVAILABLE");
        const run={id:d.id,sent:d.text,lastDone:many("done").filter(visible).at(-1),count:info.assistants,before:textOf(info.last),sawBusy:false,doneCount:many("done").filter(visible).length};
        state.run=run;state.draft=null;state.capture=null;
        const r=click(submit);if(r.ok){state.editing=false;status();return ok({run:run.id});}state.run=null;return r;
      }
      case "capture": {
        const {last,fresh,complete,busy}=status();
        if(!last || busy || (request.value!=="manual" && (!fresh || !complete)))return fail("REPLY_NOT_READY");
        const raw=textOf(last);
        if(raw.length>4*1024*1024)return fail("LIMIT_EXCEEDED");
        const formatted=last.querySelector("pre code.language-rnow-review,pre code[data-language=rnow-review]") && !/^ {0,3}```rnow-review[ \t]*$/m.test(raw) ? textOf(last,true) : "";
        if(formatted.length>4*1024*1024)return fail("LIMIT_EXCEEDED");
        state.capture={id:crypto.randomUUID(),raw,formatted};
        return ok({id:state.capture.id,length:raw.length,formattedLength:formatted.length});
      }
      case "read": {
        const {id,offset,formatted}=data(),c=state.capture;
        const value=(formatted?c?.formatted:c?.raw) || "";
        if(!c || c.id!==id || !Number.isSafeInteger(offset) || offset<0 || offset>value.length)return fail("STALE_CURSOR");
        let end=Math.min(offset+100000,value.length);
        if(end<value.length && /[\uD800-\uDBFF]/.test(value[end-1]))end--;
        return ok({text:value.slice(offset,end)});
      }
      default:return fail("UNKNOWN_ACTION");
    }
  } catch {return fail("INVALID_SITE_CONTROL");}
}
