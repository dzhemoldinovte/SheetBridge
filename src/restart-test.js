'use strict';
const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict');
const code=fs.readFileSync('Browser/worker.js','utf8');
const event=()=>{let handlers=[];return {addListener(f){handlers.push(f)},fire(...a){return Promise.all(handlers.map(f=>f(...a)))}}};
function session(throwFirst=false){
 const ports=[],timers=new Map(),badges=[];let seq=0,time=0;
 const chrome={
  runtime:{getManifest:()=>({version:'4.7.0'}),id:'chglokfhkiidobflnkpdlfifhkelnnbp',onMessage:event(),onStartup:event(),onInstalled:event(),
   connectNative(name){
    assert.equal(name,'ru.sheetbridge.tabs');
    if(throwFirst){throwFirst=false;throw Error('host not ready')}
    const p={onMessage:event(),onDisconnect:event(),responses:[],postMessage(m){p.responses.push(m)}};
    ports.push(p);return p;
   }},
  action:{onClicked:event(),setBadgeText:({text})=>badges.push(text),setTitle(){}},
  tabs:{onUpdated:event(),onActivated:event(),query:async()=>[{id:9,url:'https://docs.google.com/spreadsheets/d/demo/edit',title:'Demo'}]},
  windows:{onFocusChanged:event()}
 };
 const ctx=vm.createContext({chrome,navigator:{userAgent:'Mozilla/5.0 Edg/139.0'}, URL,URLSearchParams,Date:{now:()=>time},
   setTimeout(f,ms){timers.set(++seq,{f,ms});return seq},clearTimeout(i){timers.delete(i)}});
 vm.runInContext(code,ctx);
 return {chrome,ports,timers,badges,run(ms){
   assert.equal(timers.size,1);const [id,t]=timers.entries().next().value;
   assert.equal(t.ms,ms);timers.delete(id);time+=ms;t.f();
 }};
}
(async()=>{
 for(let restart=0;restart<2;restart++){
  const {chrome,ports,timers,badges,run}=session();
  await chrome.runtime.onStartup.fire();await chrome.runtime.onInstalled.fire();
  await chrome.tabs.onActivated.fire();await chrome.windows.onFocusChanged.fire(4);
  assert.equal(ports.length,1);
  console.log('OK Edge cold start with simultaneous events, session '+restart);
  await ports[0].onDisconnect.fire();
  assert.equal(badges.at(-1),'!');await chrome.tabs.onActivated.fire();run(1000);
  assert.equal(ports.length,2);assert.equal(badges.at(-1),'');
  await ports[0].onDisconnect.fire();assert.equal(timers.size,0);
  await ports[1].onMessage.fire({op:'list',nonce:'sample'});
  assert.equal(ports[1].responses[0].tabs[0].book,'demo');
  assert.equal(ports[1].responses[0].browser,'edge');assert.equal(ports[1].responses[0].version,'4.7.0');
  console.log('OK setup recognizes Edge version and browser');
  console.log('OK reconnect, ignore stale port, restore tab list');
  for(const ms of [1000,3000,8000,16000]){await ports.at(-1).onDisconnect.fire();run(ms)}
  await ports.at(-1).onDisconnect.fire();assert.equal(timers.size,0);
  const count=ports.length;
  await chrome.tabs.onUpdated.fire(1,{}, {url:'https://docs.google.com/spreadsheets/d/demo/edit'});
  assert.equal(ports.length,count+1);assert.equal(ports.at(-1).responses.length,0);
  console.log('OK bounded retries, no duplicate imports, wake on spreadsheet');
 }
 const {ports,run}=session(true);assert.equal(ports.length,0);run(1000);assert.equal(ports.length,1);
 console.log('OK native host startup exception recovery');
})().catch(e=>{console.error(e);process.exitCode=1});
