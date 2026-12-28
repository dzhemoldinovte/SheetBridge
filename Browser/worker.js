'use strict';
const pattern = /^https:\/\/docs\.google\.com\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9_-]+)(?:\/(?:edit|view|preview|copy)?\/?)?(?:[?#]|$)/;
function asSheet(t) {
  const match = pattern.exec(t.url || '');
  if (!match || t.incognito || (t.pendingUrl && t.pendingUrl!==t.url) || /\/copy\/?(?:[?#]|$)/.test(t.url)) return null;
  const url = new URL(t.url);
  const gid = new URLSearchParams(url.hash.slice(1)).get('gid') || url.searchParams.get('gid');
  return { tab:t.id, win:t.windowId, book:match[1], gid:/^\d+$/.test(gid) ? gid : '',
    title:(t.title || '').replace(/\s*[-–—]\s*Google (Sheets|Таблицы)$/i,'').slice(0,200) || match[1],
    active:!!t.active, time:Math.trunc(t.lastAccessed || 0) };
}
const transfers=new Map();
async function layoutRequest(m){
  const current=await chrome.tabs.get(m.tab), tab=asSheet(current);
  if(!tab||tab.book!==m.book||tab.title!==m.expectedTitle||!/^[a-f0-9]{32}$/.test(m.marker))return {error:'target'};
  const call=async(func,args=[],extra={})=>(await chrome.scripting.executeScript({target:{tabId:m.tab,...extra},func,args}))[0]?.result;
  const ui=(phase,plan={})=>call(sheetDialog,[m.book,phase,plan]);
  if(m.op==='plan'){
    if(transfers.has(m.marker))return {error:'session'};
    if(current.discarded){await chrome.tabs.update(m.tab,{active:true});return {error:'sleep'};}
    await chrome.tabs.update(m.tab,{active:true});await chrome.windows.update(current.windowId,{focused:true});
    const result=await ui('plan');
    if(!result?.ok)return result||{error:'layout'};
    if(!Array.isArray(result.names)||!result.names.length||new Set(result.names).size!==result.names.length)return {error:'layout'};
    const item={book:m.book,tab:m.tab,original:result.names,filename:'SheetBridge-'+m.marker.slice(0,12)+'.xlsx',parts:[],step:'read'};
    transfers.set(m.marker,item);
    setTimeout(()=>transfers.delete(m.marker),600000);
    return result;
  }
  const t=transfers.get(m.marker);
  if(!t||t.tab!==m.tab||t.book!==m.book)return {error:'session'};
  if(m.op==='chunk'&&t.step==='read'){
    if(t.parts.length!==Number(m.newGid)||t.parts.length>=128||!/^[A-Za-z0-9+/=]+$/.test(m.name)||m.name.length>524288)return {error:'chunk'};
    t.parts.push(m.name);return {ok:true};
  }
  if(m.op==='upload'&&t.step==='read'&&t.parts.length&&t.parts.length===Number(m.newGid)){
    t.step='picker';t.names=JSON.parse(m.name);
    if(!Array.isArray(t.names)||!t.names.length||t.names.some(n=>typeof n!=='string'||!n.trim()||t.original.includes(n))||new Set(t.names).size!==t.names.length)return {error:'changed'};
    const opened=await ui('open',{original:t.original,names:t.names});
    if(!opened?.ok)return opened||{error:'menu'};
    let frame,problem='picker';
    // A cold Drive picker can take longer than 8 s. Only poll before submission.
    // Keep room for the final target check within the 45 s host timeout.
    const deadline=Date.now()+32000;
    while(Date.now()<deadline){
      await new Promise(r=>setTimeout(r,350));
      let frames;
      try{frames=await chrome.scripting.executeScript({target:{tabId:m.tab,allFrames:true},func:uploadPicker,args:[null,null]})}
      catch{return {error:'picker-permission'};}
      const candidates=frames.filter(f=>f.frameId!==0&&f.result?.ready);
      if(candidates.length===1){frame=candidates[0];break;}
      if(candidates.length>1)return {error:'picker-count'};
      for(const f of frames)if(f.result?.stage)problem=f.result.stage;
    }
    if(!frame)return {error:problem};
    if(!(await ui('safe',{original:t.original,names:t.names}))?.ok)return {error:'changed'};
    const result=await call(uploadPicker,[t.filename,t.parts],{frameIds:[frame.frameId]});
    t.parts=[];
    if(result?.ok)t.step='uploaded';
    return result||{error:'upload'};
  }
  if(m.op==='apply'&&t.step==='uploaded'){
    t.step='selecting';
    const result=await ui('apply',t);
    if(result?.ok)t.step='checking';
    return result||{error:'select'};
  }
  if(m.op==='verify'&&t.step==='checking'){
    const result=await ui('verify',t);
    if(result?.ok)transfers.delete(m.marker);
    return result||{error:'waiting'};
  }
  return {error:'phase'};
}
// Runs only in the selected document. Never submit the default "replace" option.
async function sheetDialog(book,phase,plan){
  const wait=ms=>new Promise(r=>setTimeout(r,ms));
  const until=async(fn,ms)=>{let end=Date.now()+ms;do{const el=fn();if(el)return el;await wait(100)}while(Date.now()<end)};
  const correct=()=>location.origin==='https://docs.google.com'&&location.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/([\w-]+)\//)?.[1]===book;
  const live=()=>correct()&&document.visibilityState==='visible'&&document.hasFocus();
  const shown=el=>el&&el.getClientRects().length&&getComputedStyle(el).visibility!=='hidden';
  const all=(selector,root=document)=>Array.from(root.querySelectorAll(selector)).filter(shown);
  const text=el=>(el?.innerText||el?.textContent||'').trim().replace(/\s+/g,' ');
  const tabs=()=>Array.from(document.querySelectorAll('.docs-sheet-tab .docs-sheet-tab-name'),n=>n.textContent.trim()).filter(Boolean);
  const unique=(list)=>list.length===1?list[0]:null;
  const pick=(pattern,root=document,sel='[role=button],button,[role=menuitem],[role=option],[role=radio],label,span,div')=>{
    const candidates=all(sel,root).filter(el=>pattern.test(text(el)));
    return unique(candidates.filter(el=>!candidates.some(v=>v!==el&&el.contains(v))));
  };
  const dialogs=()=>all('[role=dialog],.modal-dialog');
  const same=()=>{const names=tabs();return names.length===plan.original.length&&plan.original.every(n=>names.includes(n))&&plan.names.every(n=>!names.includes(n))};
  function tap(el){
    if(!shown(el)||!live()||el.disabled||el.closest('[aria-disabled=true]'))return false;
    const r=el.getBoundingClientRect();
    for(const type of ['mouseover','mousedown','mouseup','click'])el.dispatchEvent(new MouseEvent(type,{bubbles:true,cancelable:true,view:window,clientX:r.left+r.width/2,clientY:r.top+r.height/2,button:0,buttons:type==='mousedown'?1:0,detail:1}));
    return true;
  }
  if(phase==='verify'){
    if(!correct())return {error:'changed'};
    const names=tabs();
    if(!dialogs().length&&names.length===plan.original.length+plan.names.length&&[...plan.original,...plan.names].every(n=>names.includes(n)))return {ok:true};
    return {error:'waiting'};
  }
  if(!await until(live,2200))return {error:'focus'};
  if(phase==='plan'){
    const names=tabs();
    if(!names.length||dialogs().length)return {error:'dialog'};
    const add=all('#docs-sheet-add,.docs-sheet-add,.docs-sheet-add-button,#docs-sheet-add-button-button,#sheet-button-add,#docs-sheet-add-button,[aria-label="Добавить лист"],[aria-label="Add Sheet"],[aria-label="Add sheet"],[data-tooltip^="Добавить лист"],[data-tooltip^="Add Sheet"]')[0];
    if(!add||add.disabled||add.getAttribute('aria-disabled')==='true'||/disabled/.test(add.className))return {error:'access'};
    return {ok:true,names};
  }
  if(!same())return {error:'changed'}; 
  if(phase!=='safe'&&phase!=='open'&&phase!=='apply')return {error:'phase'};
  if(phase==='safe')return {ok:true};
  if(phase==='open'){
    if(dialogs().length)return {error:'dialog'};
    const file=all('#docs-file-menu')[0]||pick(/^(Файл|File)$/,document,'[role=menuitem]');
    if(!tap(file))return {error:'file-menu'};
    const action=await until(()=>pick(/^(Импортировать|Импорт|Import)(…|\.{3})?$/,document,'[role=menuitem],.goog-menuitem,.goog-menuitem-content,.goog-menuitem-label'),2300);
    if(!tap(action))return {error:'import-menu'};
    return {ok:true};
  }
  const insert=/^(Вставить новые листы|Добавить новые листы|Вставить листы|Insert new sheets?|Insert new sheet\(s\))$/i;
  const origin=/^(Создать (новую )?таблицу|Заменить таблицу|Создать (новый )?документ|Create new spreadsheet|Replace spreadsheet)$/i;
  const submit=/^(Импортировать данные|Импортировать|Import data|Import)$/i;
  const dialog=await until(()=>dialogs().find(el=>text(el).includes(plan.filename)&&/импорт|import/i.test(text(el))),27000);
  if(!dialog||!live()||!same())return {error:'import-dialog'};
  let target=pick(insert,dialog);
  const selector='[role=listbox],[role=combobox],.goog-select,.goog-menu-button,select';
  const drop=all(selector,dialog).find(el=>origin.test(text(el))||insert.test(text(el)))||pick(origin,dialog);
  const replacing=()=>all(selector+', [aria-checked=true],input:checked,[aria-selected=true]',dialog).some(el=>origin.test(text(el))||origin.test(text(el.parentElement)));
  let selected=()=>all(selector,dialog).some(el=>insert.test(text(el)))||
    all('[aria-checked=true],input:checked,[aria-selected=true]',dialog).some(el=>insert.test(text(el))||insert.test(text(el.parentElement)));
  if(!selected()){
    if(!target&&drop){tap(drop);target=await until(()=>pick(insert),2000);}
    if(!target||!live()||!same())return {error:'insert-option'};
    tap(target);await wait(450);
  }
  if(!selected()&&drop&&drop.isConnected&&shown(drop)&&insert.test(text(drop)))selected=()=>insert.test(text(drop));
  if(replacing()||!selected()||!same()||!live()||!shown(dialog)||!text(dialog).includes(plan.filename))return {error:'insert-check'};
  const button=pick(submit,dialog,'button,[role=button],.goog-button,.jfk-button');
  if(!button||replacing()||!selected()||!same()||!tap(button))return {error:'import-button'};
  return {ok:true};
}
async function uploadPicker(name,parts){
  if(window===top||location.origin!=='https://docs.google.com'||!/^\/(?:u\/\d+\/)?picker(?:\/|$)/.test(location.pathname)||document.visibilityState!=='visible')return null;
  const visible=el=>el?.getClientRects().length&&getComputedStyle(el).visibility!=='hidden';
  const find=re=>Array.from(document.querySelectorAll('[role=tab],button,[role=button],span,div')).find(el=>visible(el)&&
    [el.innerText,el.getAttribute('aria-label')].some(s=>s&&re.test(s.trim())));
  const browse=find(/^(Обзор|Выбрать файл|Выбрать файлы|Browse)$/i);
  if(!browse){
    if(!name){
      const upload=find(/^(Добавить|Загрузка|Загрузить|Upload)$/i);
      if(upload&&upload.closest('[role=tab]')?.getAttribute('aria-selected')!=='true')upload.click();
      return {stage:upload?'picker-tab':'picker-loading'};
    }
    return {error:'upload-tab'};
  }
  if(!name)return {ready:true};
  if(!Array.isArray(parts)||!parts.length||parts.length>128)return {error:"chunk"};
  const data=new DataTransfer();
  data.items.add(new File(parts.map(s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0))),name,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const inputs=Array.from(document.querySelectorAll('input[type=file]')).filter(n=>!n.disabled);
  if(inputs.length===1){
    const input=inputs[0];input.files=data.files;
    input.dispatchEvent(new Event('input',{bubbles:true}));
    input.dispatchEvent(new Event('change',{bubbles:true}));
  }else if(inputs.length>1)return {error:"picker-count"};
  else{
    for(const type of ['dragenter','dragover','drop'])browse.dispatchEvent(new DragEvent(type,{bubbles:true,cancelable:true,dataTransfer:data}));
  }
  return {ok:true};
}
// Reverse direction. The workbook name and one-shot ticket stay in the
// extension. A page cannot enqueue imports or read native messages.
const recipients=new Map(), incomingBooks=new Map();
function availableBooks(){
  const result=[];
  for(const [id,b] of recipients){
    if(Date.now()-b.time>14000){recipients.delete(id);continue}
    if(!b.job)result.push({id,title:b.title});
  }
  return result;
}
function listForExcel(m,tabs){
  availableBooks();
  if(/^[a-f0-9]{32}$/.test(m.marker)&&m.name){
    const previous=recipients.get(m.marker);
    recipients.set(m.marker,{time:Date.now(),title:m.name});
    const j=previous?.job;
    if(j&&previous.title===m.name&&Date.now()-j.time<12000){
      const t=tabs.find(t=>t.tab===j.tab&&t.book===j.book&&t.title===j.title);
      if(t){t.incoming=j.names;t.destination=m.marker;return {tabs:[t,...tabs.filter(a=>a!==t)]}}
    }
  }
  return {tabs};
}
function sourceTabs(book){
  if(location.origin!=='https://docs.google.com'||location.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/([\w-]+)\//)?.[1]!==book)return null;
  const items=Array.from(document.querySelectorAll('.docs-sheet-tab')).map(el=>({
    name:el.querySelector('.docs-sheet-tab-name')?.textContent,
    selected:el.classList.contains('docs-sheet-active-tab')||el.classList.contains('docs-sheet-tab-selected')||el.getAttribute('aria-selected')==='true'
  })).filter(a=>a.name);
  return {names:items.map(a=>a.name),active:items.filter(a=>a.selected).map(a=>a.name)};
}
async function inspectSource(t){
  return (await chrome.scripting.executeScript({target:{tabId:t.tab},func:sourceTabs,args:[t.book]}))[0]?.result;
}
async function panel(m){
  if(m.op==='status')return {error:connectionError};
  if(m.op==='retry'){wake();return {error:connectionError};}
  if(m.op!=='books')connect();
  if(m.op==='books')return {books:availableBooks()};
  const [raw]=await chrome.tabs.query({active:true,currentWindow:true});
  if(!raw)return {error:'Откройте Google Таблицу.'};
  const t=asSheet(raw);
  if(!t)return {error:'Откройте Google Таблицу в этом профиле.'};
  const data=await inspectSource(t);
  if(!data?.names?.length)return {error:'Дождитесь загрузки листов.'};
  if(m.op==='preview')return {...data,tab:t.tab,book:t.book,title:t.title,books:availableBooks()};
  if(m.op!=='copy'||t.tab!==m.tab||t.book!==m.book||t.title!==m.title||!Array.isArray(m.names)||!m.names.length||!m.names.every(n=>data.names.includes(n)))return {error:'Документ изменился. Откройте меню заново.'};
  const b=recipients.get(m.id);
  if(!b||b.job||Date.now()-b.time>14000)return {error:'Проверьте активную книгу Excel.'};
  b.job={...t,names:m.names,time:Date.now()};
  return {ok:true};
}
chrome.runtime.onMessage?.addListener((m,who,answer)=>{
  if(who.id!==chrome.runtime.id||who.url!==chrome.runtime.getURL('panel.html'))return;
  panel(m).then(answer,()=>answer({error:'Откройте Google Таблицу и обновите страницу.'}));
  return true;
});
// Use the browser download manager so Google can redirect XLSX exports to
// its file server. Only a download started here, with the exact generated
// filename and ID, can be handed to the native host or removed.
async function finishExport(key){
  const job=incomingBooks.get(key);
  if(!job)return {ok:true};
  const [file]=await chrome.downloads.search({id:job.id});
  if(file?.state==='in_progress')await chrome.downloads.cancel(job.id);
  if(file?.state==='complete'&&file.filename.split(/[\\/]/).pop()===job.name&&file.exists){
    await chrome.downloads.removeFile(job.id);
  }
  incomingBooks.delete(key);
  return {ok:true};
}
async function exportRequest(m){
  if(!/^[a-f0-9]{32}$/.test(m.marker))return {error:'changed'};
  if(m.op==='exportEnd')return finishExport(m.marker);
  const raw=await chrome.tabs.get(m.tab),t=asSheet(raw);
  if(!t||t.book!==m.book||t.title!==m.expectedTitle||incomingBooks.has(m.marker))return {error:'changed'};
  const data=await inspectSource(t);
  const names=m.name?JSON.parse(m.name):data?.active;
  if(!data||!Array.isArray(names)||!names.length||new Set(names).size!==names.length||!names.every(n=>data.names.includes(n)))return {error:'selection'};
  const url=new URL(raw.url);
  url.pathname=url.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/[\w-]+/)[0]+'/export';
  const user=url.searchParams.get('authuser');
  url.search='?format=xlsx';url.hash='';
  if(user&&/^\d+$/.test(user))url.searchParams.set('authuser',user);
  const name='SheetBridge-'+m.marker+'.xlsx';
  let ok=false;
  try{
    const id=await chrome.downloads.download({url:url.href,filename:name,conflictAction:'uniquify',saveAs:false});
    incomingBooks.set(m.marker,{id,name});
    const end=Date.now()+38000;
    while(Date.now()<end){
      await new Promise(resolve=>setTimeout(resolve,300));
      const [file]=await chrome.downloads.search({id});
      if(!file||file.state==='interrupted')return {error:'access'};
      if(file.totalBytes>64*1024*1024||file.bytesReceived>64*1024*1024)return {error:'size'};
      if(file.state!=='complete')continue;
      if(file.filename.split(/[\\/]/).pop()!==name||!file.exists||file.mime?.includes('html'))return {error:'access'};
      const current=asSheet(await chrome.tabs.get(m.tab));
      if(!current||current.book!==t.book||current.title!==t.title)return {error:'changed'};
      ok=true;
      setTimeout(()=>finishExport(m.marker).catch(()=>{}),180000);
      return {ok:true,created:file.filename,names};
    }
    return {error:'timeout'};
  }catch{return {error:'download'}}
  finally{if(!ok)await finishExport(m.marker).catch(()=>{})}
}
async function request(m) {
  if(['exportBook','exportEnd'].includes(m.op))return exportRequest(m);
  if(['plan','chunk','upload','apply','verify'].includes(m.op))return layoutRequest(m);
  if (m.op === 'list') {
    const tabs = await chrome.tabs.query({});
    const result=listForExcel(m,tabs.map(asSheet).filter(Boolean).sort((a,b)=>b.time-a.time));
    const agent=globalThis.navigator;
    result.browser=agent?.userAgentData?.brands?.some(b=>b.brand==='Microsoft Edge')||/\bEdg\//.test(agent?.userAgent||'')?'edge':'other';
    result.version=chrome.runtime.getManifest?.().version;
    return result;
  }
  if(['paste','reserve','fill'].includes(m.op)) {
    const current=await chrome.tabs.get(m.tab), s=asSheet(current);
    if(s && s.book===m.book && current.discarded){await chrome.tabs.update(m.tab,{active:true});return {error:"sleep"};}
    if(!s || s.book!==m.book || !/^[a-f0-9]{32}$/.test(m.marker))throw Error('target');
    if(m.expectedTitle&&s.title!==m.expectedTitle)return {error:'changed'};
    await chrome.tabs.update(m.tab,{active:true});
    await chrome.windows.update(current.windowId,{focused:true});
    const result=await chrome.scripting.executeScript({target:{tabId:m.tab},func:insertSheet,args:[m.book,m.marker,m.name,m.op,m.newGid]});
    return result[0]?.result || {error:"unknown"};
  }
  if(m.op !== 'focus') throw new Error('op');
  const current = await chrome.tabs.get(m.tab);
  const s = asSheet(current);
  if (!s || s.book !== m.book) throw new Error('tab');
  const changes = {active:true};
  if (/^\d+$/.test(m.newGid)) {
    const u = new URL(current.url);
    if(u.searchParams.has('gid')) u.searchParams.set('gid',m.newGid);
    u.hash = 'gid='+m.newGid;
    changes.url = u.href;
  }
  await chrome.tabs.update(m.tab, changes);
  await chrome.windows.update(current.windowId,{focused:true});
  return {ok:true};
}

async function insertSheet(book, marker, requested, op="paste", expected="") {
  const wait = ms=>new Promise(r=>setTimeout(r,ms));
  const until=async(fn,ms)=>{const end=Date.now()+ms;do{const x=fn();if(x)return x;await wait(80)}while(Date.now()<end);return null};
  const correct=()=>location.origin==='https://docs.google.com'&&location.pathname.match(/^\/spreadsheets\/(?:u\/\d+\/)?d\/([\w-]+)\//)?.[1]===book;
  const focused=()=>correct()&&document.visibilityState==='visible'&&document.hasFocus();
  const all=selector=>Array.from(document.querySelectorAll(selector));
  const shown=el=>!!(el&&el.getClientRects().length&&getComputedStyle(el).visibility!=='hidden');
  const tabs=()=>all('.docs-sheet-tab').filter(el=>el.querySelector('.docs-sheet-tab-name'));
  const name=t=>t?.querySelector('.docs-sheet-tab-name')?.textContent?.trim()||'';
  const selected=t=>t.classList.contains('docs-sheet-active-tab')||t.classList.contains('docs-sheet-tab-selected')||t.getAttribute('aria-selected')==='true';
  const active=()=>tabs().find(selected);
  const gid=()=>new URLSearchParams(location.hash.slice(1)).get('gid')||new URLSearchParams(location.search).get('gid');
  const modal=()=>all('[role=dialog],.modal-dialog').some(shown);
  const tip=(msg)=>{
    const el=document.createElement('div');
    el.style.cssText='all:initial;position:fixed;top:118px;right:22px;z-index:2147483647;display:block;padding:15px 19px;max-width:330px;background:#124c44;color:white;box-shadow:0 6px 24px #0002;border-radius:12px;font:14px/1.5 Segoe UI, sans-serif;cursor:pointer';
    el.textContent='SheetBridge   ·   '+msg;
    el.addEventListener('click',()=>el.remove());document.body.appendChild(el);setTimeout(()=>el.remove(),10500);
  };
  if(!await until(focused,1700))return {error:'focus'};
  if(modal()||!active())return {error:'layout'};
  const btn=all('#docs-sheet-add,.docs-sheet-add,.docs-sheet-add-button,#docs-sheet-add-button-button,#sheet-button-add,#docs-sheet-add-button,[aria-label="Добавить лист"],[aria-label="Add Sheet"],[aria-label="Add sheet"],[data-tooltip^="Добавить лист"],[data-tooltip^="Add Sheet"]').find(shown);
  if(!btn||btn.getAttribute('aria-disabled')==='true'||btn.disabled||/disabled/.test(btn.className))return {error:'access'};
  let existing=tabs().map(name),oldGid=gid();
  if(!existing.length||!focused())return {error:'layout'};
  function mouse(el,kind,detail=1){
    const r=el.getBoundingClientRect();
    el.dispatchEvent(new MouseEvent(kind,{bubbles:true,cancelable:true,view:window,clientX:r.left+r.width/2,clientY:r.top+r.height/2,button:0,buttons:kind==='mousedown'?1:0,detail}));
  }
  const reserved=globalThis.sbReservations||(globalThis.sbReservations=new Map());
  const entry=reserved.get(marker);
  if(op==='fill'){
    if(!entry||entry.gid!==expected||entry.title!==requested||entry.book!==book||entry.expires<Date.now()||entry.dirty)return {error:'stale'};
    const target=tabs().find(t=>name(t)===requested);
    if(!target||!focused())return {error:'changed'};
    if(active()!==target)for(const type of ['mousedown','mouseup','click'])mouse(target.querySelector('.docs-sheet-tab-name'),type);
    if(!await until(()=>focused()&&gid()===expected&&name(active())===requested&&!modal(),3200))return {error:'select'};
    existing=existing.filter(n=>n!==requested);oldGid='reserved';
  }else for(const type of ['mousedown','mouseup','click'])mouse(btn,type);
  const fresh=()=>{const t=active(),next=gid(),list=tabs().map(name);
    return focused()&&t&&name(t)&&!existing.includes(name(t))&&list.length===existing.length+1&&existing.every(x=>list.includes(x))&&/^\d+$/.test(next||'')&&oldGid!==next&&!modal()?t:null;};
  const tab=await until(fresh,3500);
  if(!tab)return {error:'uncertain'};
  const newGid=gid(), created=name(tab);
  if(op==='reserve'){
    let target=requested.trim(),base=target,i=2;
    const set=new Set(existing.map(s=>s.toLowerCase()));
    while(set.has(target.toLowerCase()))target=base+' ('+(i++)+')';
    await wait(340);
    if(!fresh()||gid()!==newGid)return {error:'stale'};
    if(target&&target!==created){
      const label=active().querySelector('.docs-sheet-tab-name');
      const bounds=label.getBoundingClientRect();
      mouse(label,'dblclick',2);
      const box=await until(()=>{
        const el=document.activeElement;
        if(!el||!shown(el)||!(el.isContentEditable||el.tagName==='INPUT'||el.tagName==='TEXTAREA'))return null;
        const text=el.isContentEditable?el.textContent:el.value;
        if(text?.trim()!==created)return null;
        const rect=el.getBoundingClientRect();
        return Math.abs(rect.top-bounds.top)<45&&rect.right>=bounds.left-35&&rect.left<=bounds.right+35?el:null;
      },850);
      if(box&&focused()&&gid()===newGid){
        if(box.isContentEditable)box.textContent=target;
        else box.value=target;
        box.dispatchEvent(new Event('input',{bubbles:true}));
        for(const type of ['keydown','keyup'])box.dispatchEvent(new KeyboardEvent(type,{bubbles:true,cancelable:true,key:'Enter',code:'Enter',keyCode:13,which:13}));
        await wait(150);
        if(document.activeElement===box&&focused()&&gid()===newGid)box.blur();
      }else if(focused()&&gid()===newGid&&document.activeElement?.blur)document.activeElement.blur();
      await wait(360);
    }
    const final=name(active());
    if(!focused()||gid()!==newGid||!final||existing.includes(final)||modal()||![created,target].includes(final))return {error:'changed'};
    const ticket={book,title:final,gid:newGid,expires:Date.now()+600000,dirty:false};
    reserved.set(marker,ticket);
    const dirty=e=>{if(e.isTrusted&&e.inputType!=='insertFromPaste')ticket.dirty=true};
    const events=['keydown','pointerdown','beforeinput'];
    events.forEach(e=>window.addEventListener(e,dirty,true));
    ticket.release=()=>{reserved.delete(marker);events.forEach(e=>window.removeEventListener(e,dirty,true));};
    setTimeout(ticket.release,600000);
    return {ok:true,created:final,gid:newGid};
  }
  await wait(350);
  const cell=()=>document.querySelector('#t-name-box, #t-name-box input, .waffle-name-box input, input[aria-label="Name box"],input[aria-label="Поле имени"],input[aria-label="Диапазон"],.waffle-name-box');
  const ready=()=>{
    const box=cell(),a1=String(box?.value||box?.querySelector('input')?.value||box?.textContent||'').trim();
    return (op!=='fill'||(!entry.dirty&&gid()===expected&&created===requested))&&fresh()&&gid()===newGid&&name(active())===created&&/^A1(?::A1)?$/i.test(a1);
  };
  if(!await until(ready,1200)){
    if(focused())tip('Проверьте новый лист и вставьте данные в A1 с помощью Ctrl+V.');
    return {error:'manual',created};
  }
  // Accept one clipboard event only when its per-transfer tag, sheet and A1 all match.
  // Keep the edit guard active until the last paste.
  let seen=false,blocked=false,handled=false;
  const frame=document.querySelector('iframe.docs-texteventtarget-iframe');
  let doc=document;
  try{if(frame?.contentDocument&&document.activeElement===frame)doc=frame.contentDocument;}catch{}
  let patch=null,receiver=null;
  function asText(grid){
    const col=n=>{let s='';while(n>0){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26)}return s};
    const index=(s,base)=>!s?base:s[0]==='['?base+Number(s.slice(1,-1)):Number(s);
    const ref=(s,base,isCol)=>{
      const n=index(s,base);
      if(!Number.isInteger(n)||n<1)throw Error('address');
      return (s&&s[0]!=='['?'$':'')+(isCol?col(n):String(n));
    };
    // Scientific notation is independent of the destination's decimal separator.
    const decimal=s=>s.replace(/^(-?)(\d*)\.(\d*)(?:[Ee]([+-]?\d+))?$/,(_,sign,left,right,exp)=>
      sign+((left+right).replace(/^0+(?=\d)/,'')||'0')+'E'+(Number(exp||0)-right.length));
    function convert(expr,r,c){
      if(!expr.startsWith('=IFERROR('))throw Error('unexpected formula');
      return expr.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'!|\bR(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![\w\[])|\bR(\[-?\d+\]|\d+)?(?![\w\[])|\bC(\[-?\d+\]|\d+)?(?![\w\[])|(?:\d+\.\d*|\.\d+)(?:[Ee][+-]?\d+)?|,/g,
        (s,row,column,rs,cs)=>{
          if(s===',')return ';';
          if(s[0]==='"'||s[0]==="'")return s;
          if(s[0]==='R'&&s.includes('C'))return ref(column,c,true)+ref(row,r,false);
          if(s[0]==='R')return ref(rs,r,false);
          if(s[0]==='C')return ref(cs,c,true);
          return decimal(s);
        });
    }
    const quote=s=>/[\r\n\t]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;
    const rows=Array.from(grid.rows);
    const text=rows.map((row,i)=>Array.from(row.cells,(td,j)=>{
      const f=td.getAttribute('data-sheets-formula');
      if(f)return quote(convert(f,i+1,j+1));
      if(!td.hasAttribute('data-sheets-value'))return '';
      const value=JSON.parse(td.getAttribute('data-sheets-value'));
      if(value[1]===3)return decimal(String(value[3]));
      if(value[1]===4)return value[4]?'TRUE':'FALSE';
      return value[2]?quote("'"+value[2]):'';
    }).join('\t')).join('\n');
    return {text,end:col(rows[0].cells.length)+rows.length};
  }
  const capture=e=>{
    if(seen||!ready()||!e.clipboardData?.getData('text/html').includes('sb-'+marker)){
      e.preventDefault();e.stopImmediatePropagation();blocked=true;return;
    }
    if(op==='fill'){
      // Sheets can discard data-sheets-formula during an external HTML paste.
      // Keep the typed and formatted paste, then apply a same-sized TSV grid.
      try {
        const html=e.clipboardData.getData('text/html');
        const grid=new DOMParser().parseFromString(html,'text/html').getElementById('sb-'+marker);
        if(!grid||grid.tagName!=='TABLE')throw Error('table');
        if(grid.querySelector('[data-sheets-formula]')){
          patch=asText(grid);
          receiver=e.target;
        }
      } catch {
        e.preventDefault();e.stopImmediatePropagation();blocked=true;return;
      }
    }
    seen=true;
  };
  const last=e=>{handled=e.defaultPrevented;};
  doc.defaultView.addEventListener('paste',capture,true);
  doc.defaultView.addEventListener('paste',last,false);
  let dispatched=false;
  try{if(ready())dispatched=doc.execCommand('paste');}catch{}
  finally{doc.defaultView.removeEventListener('paste',capture,true);doc.defaultView.removeEventListener('paste',last,false);}
  if(blocked||!seen){
    if(focused())tip(blocked?'Буфер изменился. Автовставка остановлена.':'Проверьте новый лист. Если он пуст, выберите A1 и нажмите Ctrl+V.');
    return {error:blocked?'clipboard':'manual',created};
  }
  await wait(700);
  if(patch){
    const box=cell(),selection=String(box?.value||box?.querySelector('input')?.value||box?.textContent||'').trim();
    if(entry.dirty||!focused()||gid()!==expected||name(active())!==requested||modal()||!['A1','A1:'+patch.end].includes(selection))return {error:'changed'};
    const data=new DataTransfer();
    data.setData('text/plain',patch.text);
    const fire=new ClipboardEvent('paste',{bubbles:true,cancelable:true,clipboardData:data});
    if(!receiver?.isConnected||receiver.dispatchEvent(fire))return {error:'manual',created};
    await wait(650);
  }
  if(op==='fill')entry.release();
  if(op==='fill'){
    const ok=!!(handled||dispatched)&&focused()&&name(active())===created&&gid()===newGid&&!modal();
    return {ok,created,gid:newGid,error:ok?'':'uncertain'};
  }
  let final=created;
  if((handled||dispatched)&&focused()&&gid()===newGid&&name(active())===created&&!modal()&&requested){
    let target=requested.trim(),base=target,i=2;
    const set=new Set(existing.map(s=>s.toLowerCase()));
    while(set.has(target.toLowerCase()))target=base+' ('+(i++)+')';
    if(target&&target!==created){
      const label=active().querySelector('.docs-sheet-tab-name');
      mouse(label,'dblclick',2);
      // Some versions of Sheets mount the editor outside the tab strip.
      const box=await until(()=>{
        const el=document.activeElement;
        if(!el||!['INPUT','TEXTAREA'].includes(el.tagName)||!shown(el)||el.value!==created)return null;
        const r=el.getBoundingClientRect(),t=tab.getBoundingClientRect();
        return r.bottom>=t.top-4&&r.top<=t.bottom+4&&r.right>=t.left-4&&r.left<=t.right+4?el:null;
      },900);
      if(box&&focused()&&gid()===newGid){
        box.value=target;box.dispatchEvent(new Event('input',{bubbles:true}));
        for(const type of ['keydown','keyup'])box.dispatchEvent(new KeyboardEvent(type,{bubbles:true,cancelable:true,key:'Enter',code:'Enter',keyCode:13,which:13}));
        await wait(120);
        if(document.activeElement===box&&box.value===target&&focused()&&gid()===newGid)box.blur();
        if(await until(()=>gid()===newGid&&name(active())===target,500))final=target;
      }
    }
  }
  if(focused())tip('Проверьте данные на новом листе. Если они не появились, выберите A1 и нажмите Ctrl+V.');
  return {ok:seen&&(handled||dispatched),error:handled||dispatched?'':'manual',created:final};
}
let port;
let timer=null,attempt=0,connectionError='';
const delays=[1000,3000,8000,16000];
// A browser profile can start before its native host is available. Reconnect
// only the transport. Never resend an import or a deletion request.
function offline(reason){
  connectionError=reason||'Не удалось запустить модуль SheetBridge.';
  chrome.action.setBadgeText({text:'!'});
  chrome.action.setTitle?.({title:'SheetBridge · '+connectionError});
  if(timer===null&&attempt<delays.length){
    timer=setTimeout(()=>{timer=null;connect()},delays[attempt++]);
  }
}
function wake(){
  if(port)return;
  if(timer!==null){clearTimeout(timer);timer=null}
  attempt=0;
  connect();
}
function connect(){
  if(port||timer!==null)return;
  if(!chrome.runtime.connectNative){
    offline('Браузер не разрешил связь с приложением.');
    return;
  }
  let p;
  try{p=chrome.runtime.connectNative('ru.sheetbridge.tabs')}
  catch(e){offline(e.message);return}
  port=p;
  const opened=Date.now();
  function lost(reason){
    if(port!==p)return;
    port=null;
    if(Date.now()-opened>30000)attempt=0;
    recipients.clear();
    transfers.clear();
    offline(reason);
  }
  p.onDisconnect.addListener(()=>lost(chrome.runtime.lastError?.message));
  p.onMessage.addListener(async m=>{
    if(port!==p)return;
    attempt=0;
    let result;
    try{result=await request(m)}catch{result={error:'closed'}}
    if(port!==p)return;
    try{p.postMessage({...result,nonce:m.nonce})}
    catch(e){lost(e.message);try{p.disconnect()}catch{}}
  });
  connectionError='';
  chrome.action.setBadgeText({text:''});
  chrome.action.setTitle?.({title:'SheetBridge · скопировать в Excel'});
}
chrome.runtime.onInstalled.addListener(wake);
chrome.runtime.onStartup.addListener(wake);
chrome.action.onClicked.addListener(wake);
chrome.tabs.onActivated?.addListener(()=>connect());
chrome.windows?.onFocusChanged?.addListener(id=>{if(id>=0)connect()});
chrome.tabs.onUpdated.addListener((id,changes,t)=>{if(pattern.test(t.url||''))connect()});
// Covers enabling the extension in an already running Edge profile and
// recovering a discarded service worker. Concurrent events reuse one port.
if(chrome.runtime.id)connect();


