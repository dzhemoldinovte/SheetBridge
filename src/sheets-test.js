'use strict';
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict');
const source=fs.readFileSync('Browser/worker.js','utf8');
const lib=source.slice(source.indexOf('async function insertSheet('),source.indexOf('let port;'));
async function scenario(mode) {
 let clock=0, events=[], inserts=0, pasted=0, clicks=0;
 const tab=(label,on)=>({label,active:on,classList:{contains:s=>s==='docs-sheet-active-tab'&&t.active},getAttribute:()=>null});
 const tabs=[];
 function add(label){
   for(const t of tabs)t.active=false;
   const node=tab(label,true);
   node.classList={contains:s=>s==='docs-sheet-active-tab'&&node.active};
   node.querySelector=()=>({textContent:node.label,getBoundingClientRect:()=>({width:80,height:30,left:100,top:200}),dispatchEvent:()=>true});
   tabs.push(node);
 }
 add('Продажи');
 const location={origin:'https://docs.google.com',pathname:'/spreadsheets/d/'+(mode==='other'?'changed':'target')+'/edit',hash:'#gid=0',search:''};
 const btn={disabled:mode==='view',className:'docs-sheet-add',getClientRects:()=>[1],getAttribute:()=>null,getBoundingClientRect:()=>({width:20,height:20,left:0,top:0}),dispatchEvent:e=>{
   if(e.type==='click'){clicks++; if(mode==='locked')return;inserts++;add('Лист 2');location.hash='#gid=582';
   if(mode==='race')location.pathname='/spreadsheets/d/different/edit';}
 }};
 const key='f'.repeat(32);
 const doc={visibilityState:'visible',hasFocus:()=>true,body:{appendChild(){}},createElement:()=>({style:{},addEventListener(){},remove(){}}),
  defaultView:{addEventListener:(type,fn,capture)=>events.push({type,fn,capture}),removeEventListener:(type,fn)=>{events=events.filter(q=>q.fn!==fn)}},
  querySelectorAll:s=>s==='.docs-sheet-tab'?tabs:s.startsWith('#docs-sheet-add')?[btn]:[],
  querySelector:s=>s.startsWith('#t-name-box')?{value:mode==='moved'?'B3':'A1'}:null,
  execCommand:cmd=>{
   assert.equal(cmd,'paste');if(mode==='blocked')return false;
   let stop=false;
   const e={clipboardData:{getData:()=>mode==='changed'?'other':'<table id="sb-'+key+'">'},preventDefault(){this.defaultPrevented=true;},stopImmediatePropagation(){stop=true;}};
   events.find(q=>q.capture).fn(e);if(!stop){pasted++;e.preventDefault();events.find(q=>!q.capture).fn(e);}return true;
  }
 };
 const ctx=vm.createContext({document:doc,window:{},location,URLSearchParams,Date:{now:()=>clock},setTimeout:(fn,ms)=>{clock+=ms;fn()},getComputedStyle:()=>({visibility:'visible'}),MouseEvent:class{constructor(type){this.type=type}}});
 vm.runInContext(lib,ctx);
 const r=await ctx.insertSheet('target',key,'Продажи');
 assert.equal(pasted,mode==='ok'?1:0,mode);
 assert.equal(!!r.ok,mode==='ok');
 assert.equal(clicks,mode==='view'||mode==='other'?0:1);
 assert.equal(events.length,0);
 assert(inserts<=1);console.log('OK '+mode+' => '+(r.error||'paste')+' / '+pasted);
}
(async()=>{for(const scenarioName of ['ok','other','view','locked','race','moved','blocked','changed'])await scenario(scenarioName);})();

async function pickerTest(mode){
 let now=0, uploads=0;
 const tab={url:'https://docs.google.com/spreadsheets/d/demo/edit',title:'Demo',id:10,windowId:5};
 const chrome={runtime:{},tabs:{get:async()=>tab,update:async()=>{}},windows:{update:async()=>{}},
  scripting:{executeScript:async({target,args,func})=>{
   if(func.name==='sheetDialog')return [{result:{ok:args[1]!=='safe'||mode!=='changed',names:['Data']}}];
   if(target.allFrames)return [{frameId:2,result:now<14000||mode==='timeout'?{stage:'picker-loading'}:{ready:true}}];
   uploads++;return [{result:{ok:true}}];
  }}};
 const ctx=vm.createContext({chrome,URL,URLSearchParams,Date:{now:()=>now},setTimeout:(fn,ms)=>{if(ms<600000){now+=ms;fn()}}});
 vm.runInContext(source.slice(0,source.indexOf('async function request(')),ctx);
 const m={tab:10,book:'demo',expectedTitle:'Demo',marker:'a'.repeat(32)};
 await ctx.layoutRequest({...m,op:'plan'});
 await ctx.layoutRequest({...m,op:'chunk',name:'YQ==',newGid:'0'});
 const upload={...m,op:'upload',name:'["Summary"]',newGid:'1'};
 const result=await ctx.layoutRequest(upload);
 assert.equal(result.error,mode==='timeout'?'picker-loading':mode==='changed'?'changed':undefined);
 assert.equal((await ctx.layoutRequest(upload)).error,'phase');
 assert.equal(uploads,mode==='slow'?1:0);
 assert(now>=14000&&now<35000);console.log('OK picker '+mode+', uploads '+uploads);
}
(async()=>{for(const mode of ['slow','timeout','changed'])await pickerTest(mode)})();

// Exercise the actual apply/verify guards, including ambiguous "Replace" states.
async function importTest(mode){
 let clock=0,clicks=0,names=['Base'];
 const el=(text,click)=>({innerText:text,textContent:text,getClientRects:()=>[1],
   getBoundingClientRect:()=>({left:0,top:0,width:20,height:10}),contains:()=>false,closest:()=>null,
   dispatchEvent:e=>{if(e.type==='click'&&click)click()},isConnected:true});
 const choice=el(mode==='replace'?'Заменить таблицу':'Вставить новые листы');
 const submit=el('Импортировать данные',()=>clicks++);
 if(mode==='blocked')submit.disabled=true;
 const modal=el('Импортировать SheetBridge-demo.xlsx');
 modal.querySelectorAll=s=>s.includes('goog-select')?(mode==='conflict'?[choice,el('Replace spreadsheet')]:[choice]):
   s.includes('jfk-button')?[submit]:s.includes('aria-checked')?[]:[choice];
 let show=true;
 const document={visibilityState:'visible',hasFocus:()=>mode!=='blur',
   querySelectorAll:s=>s.includes('docs-sheet-tab')?names.map(n=>el(n)):s.includes('modal-dialog')&&show?[modal]:[]};
 const ctx=vm.createContext({document,window:{},location:{origin:'https://docs.google.com',pathname:'/spreadsheets/d/demo/edit'},
  getComputedStyle:()=>({visibility:'visible'}),Date:{now:()=>clock},setTimeout:(fn,ms)=>{clock+=ms;fn()},
  MouseEvent:class{constructor(type){this.type=type}}});
 vm.runInContext(source.slice(source.indexOf('async function sheetDialog('),source.indexOf('async function uploadPicker(')),ctx);
 const data={original:['Base'],names:['A','B'],filename:'SheetBridge-demo.xlsx'};
 if(mode==='changed')names.push('Other');
 if(mode==='file')data.filename='wrong.xlsx';
 const result=await ctx.sheetDialog('demo','apply',data);
 assert.equal(!!result.ok,mode==='ok',mode);
 assert.equal(clicks,mode==='ok'?1:0,mode);
 if(mode==='ok'){
   show=false;
   for(const [tabs,ok] of [[['Base','A'],false],[['A','B'],false],[['Base','A','B','Other'],false],[['Base','A','B'],true]]){
    names=tabs;assert.equal(!!(await ctx.sheetDialog('demo','verify',data)).ok,ok);
   }
 }
 console.log('OK import guard '+mode+' / '+clicks);
}
(async()=>{for(const scenario of ['ok','replace','conflict','blur','blocked','changed','file'])await importTest(scenario)})();
