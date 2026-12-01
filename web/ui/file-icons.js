(function(root,build){
  const api=build();if(typeof module==="object" && module.exports)module.exports=api;else root.RNowFileIcons=api;
})(globalThis,function(){
  "use strict";
  // Original 20-unit line drawings. File type remains identifiable in monochrome.
  const page="M4 2.5h8l4 4v11H4z M12 2.5v4h4";
  const types={
    folder:["Папка","M2 6V4h6l2 2h8v10H2z M2 7h16"],
    file:["Файл",page+" M7 10h6 M7 13h5"], text:["Текст",page+" M6.5 10h7 M6.5 12.5h7 M6.5 15h4"],
    md:["Markdown","M1.5 4.5h17v11h-17z M4 12V8l2.3 2.7L8.6 8v4 M13.6 7.7v4.8 M11.7 10.8l1.9 2 1.9-2","info"],
    js:["JavaScript","M2 3h16v14H2z M8.8 7.5v4.2q0 2.7-2.9 1.4 M14.7 8.1q-3.6-1.6-3.5 1 .1 1 1.8 1.5 2.6.9 1.5 2.4-1.2 1.3-3.4.1","warning"],
    ts:["TypeScript","M2 3h16v14H2z M4 8h5 M6.5 8v5.3 M15 8.1q-3.5-1.5-3.4 1 .1 1 1.7 1.5 2.6.9 1.6 2.4-1.2 1.3-3.4.1","syntax-number"],
    html:["HTML","M6 6.5 2.3 10 6 13.5 M14 6.5l3.7 3.5-3.7 3.5 M11.6 4.3l-3.2 11.4","warning"],
    css:["CSS","M7.8 3.5 5.2 16.5 M14.6 3.5 12 16.5 M3.7 8h13.4 M2.8 12.2h13.3","syntax-key"],
    json:["JSON","M7.1 3.3H6c-1.5 0-1.7 1.1-1.7 2.7v1.5c0 1.5-.7 2.2-2 2.5 1.3.3 2 1 2 2.5V14c0 1.5.2 2.7 1.7 2.7h1.1 M12.9 3.3H14c1.5 0 1.7 1.1 1.7 2.7v1.5c0 1.5.7 2.2 2 2.5-1.3.3-2 1-2 2.5V14c0 1.5-.2 2.7-1.7 2.7h-1.1","syntax-key"],
    module:["Модуль VBA","M2.5 3.5h15v13h-15z M2.5 7h15 M7.2 9.5 5.4 11.5l1.8 2 M12.8 9.5l1.8 2-1.8 2 M10.6 9.2l-1.2 4.5","syntax-number"],
    vbaClass:["Класс VBA","M2.5 3h8v6h-8z M9.5 11h8v6h-8z M6.5 9v4.5h3 M5 5.8h3 M12 14h3","syntax-key"],
    vbaForm:["Форма VBA","M2 3.5h16v13H2z M2 7h16 M4.6 9.5h5v3.8h-5z M12 10h3 M12 13h2","info"],
    vbaDocument:["Модуль документа VBA",page+" M8.2 9.5l-2.2 2.2 2.2 2.2 M11.8 9.5l2.2 2.2-2.2 2.2","syntax-number"],
    workbook:["Книга Excel","M4 2.5h12.5v15H4z M7.5 2.5v15 M9.5 6h4.5 M9.5 9h4.5 M9.5 12h4.5","success"],
    sheet:["Лист","M2 3.5h16v13H2z M2 7h16 M6 7v9.5","success"],
    table:["Таблица","M2 3.5h16v13H2z M2 7.4h16 M2 12h16 M8 7.4v9.1","success"],
    range:["Диапазон","M2.5 7V3h4 M13.5 3h4v4 M17.5 13v4h-4 M6.5 17h-4v-4 M6.5 7h7v6h-7z","success"],
    chart:["Диаграмма","M3 3v13h14 M6.2 13v-3 M10 13V5.8 M13.8 13V8","info"],
    image:["Изображение","M2 3.4h16v13.2H2z M2 14l5.7-5.5 3.1 3.1 2.6-2.6 4.6 4.4 M12.5 6.5h.1","info"],
    pdf:["PDF",page+" M6 14c2.7-2.1 4.6-7.2 3.5-6.5-1.8 1.2.7 6.7 3.4 5.6 2.2-1.3-5.5-2.4-6.9.9","danger"],
    slides:["Презентация","M2 3h16v10H2z M10 13v3 M6.5 17.5 10 16l3.5 1.5","warning"],
    mail:["Сообщение","M2 5h16v11H2z M2.5 5.5l7.5 5.2 7.5-5.2","info"],
    db:["База данных","M3 5c0-3 14-3 14 0s-14 3-14 0z M3 5v9c0 3 14 3 14 0V5 M3 9.5c0 3 14 3 14 0","syntax-key"]
  };
  const extensions={md:"md",markdown:"md",js:"js",mjs:"js",cjs:"js",jsx:"js",ts:"ts",tsx:"ts",html:"html",htm:"html",css:"css",
    json:"json",jsonl:"json",bas:"module",cls:"vbaClass",frm:"vbaForm",pdf:"pdf",png:"image",jpeg:"image",jpg:"image",webp:"image",gif:"image",svg:"image",
    xls:"workbook",xlsm:"workbook",xlsx:"workbook",xlam:"workbook",csv:"table",txt:"text",doc:"text",docx:"text",ppt:"slides",pptx:"slides",eml:"mail",msg:"mail",accdb:"db"};
  const nodes={studio:"folder",folder:"folder",workbook:"workbook",sheets:"sheet",sheet:"sheet",chart:"chart",table:"table",range:"range",modules:"module"};
  function kind(n){
    if(n.kind==="vba")return ({2:"vbaClass",3:"vbaForm",100:"vbaDocument"})[n.componentType]||"module";
    const ext=/\.([a-z0-9]+)$/i.exec(n.path||n.filename||n.name||"");
    if(Object.hasOwn(nodes,n.kind))return nodes[n.kind];
    const suffix=ext?.[1].toLowerCase();return Object.hasOwn(extensions,suffix)?extensions[suffix]:"file";
  }
  function label(n){return types[kind(n)][0];}
  function draw(n){
    const [title,d,tone]=types[kind(n)],ns="http://www.w3.org/2000/svg",svg=document.createElementNS(ns,"svg"),path=document.createElementNS(ns,"path");
    svg.setAttribute("viewBox","0 0 20 20");svg.setAttribute("class","file-icon");svg.setAttribute("aria-hidden","true");
    if(tone)svg.style.color="var(--"+tone+")";path.setAttribute("d",d);svg.append(path);return svg;
  }
  return {kind,label,draw};
});
