'use strict';
const el=id=>document.getElementById(id);
const send=message=>chrome.runtime.sendMessage(message);
let info,done=false;
const selected=()=>Array.from(document.querySelectorAll('input:checked'),i=>i.value);
function refresh(){
  el('copy').disabled=done||!el('book').value||!selected().length;
  el('copy').textContent='Скопировать в Excel · '+selected().length;
}
function books(items){
  const box=el('book'),old=box.value;
  if(box.matches(':focus')&&items.some(b=>b.id===old))return;
  box.replaceChildren(...items.map(b=>new Option(b.title,b.id)));
  if(!items.length)box.add(new Option('Откройте книгу в Excel',''));
  else if(old&&items.some(b=>b.id===old))box.value=old;
  else if(items.length>1||old){box.add(new Option('Выберите книгу…',''),0);box.value=''}
  refresh();
}
async function connection(retry=false){
  try{
    const r=await send({op:retry?'retry':'status'});
    el('offline').hidden=!r.error;
    el('reason').textContent=r.error?'Нет связи с приложением. Проверьте установку SheetBridge в Windows. '+r.error:'';
  }catch{el('offline').hidden=false;el('reason').textContent='Перезагрузите расширение в браузере.'}
}
el('retry').onclick=()=>connection(true);
connection();
setInterval(()=>connection(),2000);
async function init(){
  info=await send({op:'preview'});
  if(info.error){el('title').textContent=info.error;return}
  el('title').textContent=info.title;
  for(const name of info.names){
    const row=document.createElement('label'),check=document.createElement('input');
    check.type='checkbox';check.value=name;check.checked=info.active.includes(name);
    row.append(check,document.createTextNode(name));el('list').append(row);
  }
  el('form').hidden=false;books(info.books);
  el('list').onchange=el('book').onchange=refresh;
  setInterval(async()=>{if(!done)try{const r=await send({op:'books'});if(!done)books(r.books||[])}catch{books([]);el('error').textContent='Нет связи. Откройте расширение заново.'}},1800);
}
el('copy').onclick=async()=>{
  if(done)return;
  done=true;el('copy').disabled=true;
  let r;try{r=await send({op:'copy',book:info.book,tab:info.tab,title:info.title,names:selected(),id:el('book').value});}catch{el('error').textContent='Проверьте Excel перед повтором. Ответ от расширения не получен.';return}
  if(r.ok){window.close();return}
  done=false;el('error').textContent=r.error;refresh();
};
init().catch(()=>{el('title').textContent='Обновите страницу Google Таблицы.'});
