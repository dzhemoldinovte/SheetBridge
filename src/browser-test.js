'use strict';
const fs=require('node:fs'),vm=require('node:vm'),crypto=require('node:crypto'),assert=require('node:assert/strict'),cp=require('node:child_process');
const key=JSON.parse(fs.readFileSync('Browser/manifest.json')).key;
const id=crypto.createHash('sha256').update(Buffer.from(key,'base64')).digest('hex').slice(0,32).replace(/./g,x=>String.fromCharCode(97+parseInt(x,16)));
assert.equal(id,'chglokfhkiidobflnkpdlfifhkelnnbp');
const originId=process.argv.includes('--chrome-store')?'ecaephddkegacaopdbigenpkpbcnegec':id;
console.log('Native Messaging test for',originId);
const sheet={url:'https://docs.google.com/spreadsheets/u/1/d/target/edit?gid=1#gid=0',title:'Дашборд - Google Таблицы',id:19,windowId:9,active:true};
const list=[sheet,{...sheet,incognito:true},{...sheet,url:'https://docs.google.com/document/d/hidden/edit'},{...sheet,url:'https://docs.google.com.evil.com/spreadsheets/d/other/edit'}];
const event={addListener(fn){}};
let receive,changed=false;
const fake={runtime:{onInstalled:event,onStartup:event},action:{onClicked:event,setBadgeText(){}},tabs:{onUpdated:event,query:async()=>list,get:async()=>sheet,update:async(id,changes)=>{
 assert.equal(id,19);if(!changes.url)return;assert.equal(changes.url,'https://docs.google.com/spreadsheets/u/1/d/target/edit?gid=777#gid=777');changed=true;
}},windows:{update:async(win)=>assert.equal(win,9)}};
fake.scripting={executeScript:async s=>{assert.equal(s.target.tabId,19);assert.equal(s.args[0],'target');assert.equal(s.args[2],'Продажи');return [{result:{ok:true,created:'Лист 2'}}];}};
const ctx=vm.createContext({chrome:fake,URL,URLSearchParams});
vm.runInContext(fs.readFileSync('Browser/worker.js','utf8'),ctx);
(async()=>{
 assert.equal((await ctx.request({op:'list'})).tabs.length,1);
 await assert.rejects(ctx.request({op:'focus',tab:19,book:'changed'}));
 assert.equal((await ctx.request({op:'paste',tab:19,book:'target',marker:'a'.repeat(32),expectedTitle:'Другая таблица'})).error,'changed');
 console.log('OK tabs filter, changed URL and title rejected');
 const host=cp.spawn('.\\SheetBridgeHost.exe',['chrome-extension://'+originId+'/'],{windowsHide:true});
 console.log('pid',host.pid);host.stderr.pipe(process.stderr);host.on('exit',c=>console.log('host exit',c));const timer=setTimeout(()=>{host.kill();process.exit(2)},15000);
 fake.runtime.connectNative=()=>({onMessage:{addListener:fn=>{receive=fn}},onDisconnect:event,postMessage:m=>{
  const b=Buffer.from(JSON.stringify(m)),n=Buffer.alloc(4);n.writeUInt32LE(b.length);host.stdin.write(Buffer.concat([n,b]));
 }});
 ctx.connect();
 let buf=Buffer.alloc(0);
 host.stdout.on('data',data=>{
  buf=Buffer.concat([buf,data]);
  while(buf.length>=4&&buf.length>=4+buf.readUInt32LE(0)){
   const size=buf.readUInt32LE(0);
   console.log('received'); receive(JSON.parse(buf.subarray(4,size+4)));buf=buf.subarray(4+size);
  }
 });
 await new Promise(r=>setTimeout(r,1500));
 const client=cp.spawn('.\\BridgeTests.exe',['pipe'],{windowsHide:true,stdio:'inherit'});
 client.on('exit',code=>{
  clearTimeout(timer);host.stdin.end();assert.equal(code,0);assert(changed);console.log('OK focus verified');
 });
})();
