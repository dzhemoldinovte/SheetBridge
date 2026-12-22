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
