using System;
using System.IO;

using System.Web.Script.Serialization;
using System.Text;
using System.Threading.Tasks;
using System.Diagnostics;

using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
namespace SheetBridge {
 internal class Tab {
  public string title {get;set;} public string gid {get;set;} public string book {get;set;}
  public int tab {get;set;} public bool active {get;set;} public long time {get;set;}
  internal int pid;
  public string[] incoming {get;set;}
  public string destination {get;set;}
  internal long window;
  internal bool Manual {get{return window!=0;}}
  public override string ToString(){if(Manual)return title+"  ·  Ctrl+V";return (active?"●  ":"     ")+title+"   ·   …"+book.Substring(Math.Max(0,book.Length-7));}
  internal static Tab Url(string input){
   var m=Regex.Match(input.Trim(),@"^https://docs\.google\.com/spreadsheets/(?:u/\d+/)?d/([a-zA-Z0-9_-]+)(?:/edit|/view|/)?(?:[?#].*)?$");
   if(!m.Success)throw new Exception("Укажите ссылку на документ Google Таблиц, например https://docs.google.com/spreadsheets/d/…/edit");
   return new Tab{book=m.Groups[1].Value,gid=Regex.Match(input,@"[?#&]gid=(\d+)").Groups[1].Value,title="По ссылке"};
  }
 }
 internal class Reply {public string browser {get;set;} public string version {get;set;} public string[] names {get;set;} public string gid {get;set;} public string nonce {get;set;} public bool ok {get;set;} public string error {get;set;} public string created {get;set;} public Tab[] tabs {get;set;}}
 internal static class Wire {
  internal const string Id="chglokfhkiidobflnkpdlfifhkelnnbp";
  // Populate only from this project's verified Microsoft Partner Center listing.
  // Never take an extension ID from a webpage, CLI or an inbound message.
  internal const string EdgeStoreId="";
  // Verified Chrome Web Store listing for SheetBridge for Excel.
  internal const string ChromeStoreId="ecaephddkegacaopdbigenpkpbcnegec";
  internal static string[] Origins(){
   return new[]{Id,EdgeStoreId,ChromeStoreId}.Where(id=>Regex.IsMatch(id,@"\A[a-p]{32}\z")).Distinct()
    .Select(id=>"chrome-extension://"+id+"/").ToArray();
  }
  internal static string Home=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"SheetBridge");
  internal static string Json(object o){return new JavaScriptSerializer().Serialize(o);}
  internal static T Read<T>(string s){return new JavaScriptSerializer().Deserialize<T>(s);}
  static byte[] Take(Stream s,int n) {
   if(n<1||n>1048576)throw new IOException();
   byte[] b=new byte[n]; int off=0;
   while(off<n){int got=s.Read(b,off,n-off); if(got==0) throw new EndOfStreamException();off+=got;}return b;
  }
  internal static string Receive(Stream s){return Encoding.UTF8.GetString(Take(s,BitConverter.ToInt32(Take(s,4),0)));}
  internal static void Send(Stream s,string text){
   var b=Encoding.UTF8.GetBytes(text);var len=BitConverter.GetBytes(b.Length);
   s.Write(len,0,4);s.Write(b,0,b.Length);s.Flush();
  }
  static string Name(int pid){return @"Local\SheetBridge_v1_"+pid;}
  static void Put(System.IO.MemoryMappedFiles.MemoryMappedFile map,string txt){
   using(var stream=map.CreateViewStream())Send(stream,txt);
  }
  static string Get(System.IO.MemoryMappedFiles.MemoryMappedFile map){
   using(var stream=map.CreateViewStream())return Receive(stream);
  }
#if HOST
  static int opTimeout(Dictionary<string,object> req){return new[]{"upload","apply","exportBook"}.Contains((string)req["op"])?45000:15000;}
  [STAThread] public static void Main(string[] args) {
   if(args.Length==0 || !Origins().Contains(args[0],StringComparer.Ordinal))return;
   var input=Console.OpenStandardInput(); var output=Console.OpenStandardOutput();
   var responses=new System.Collections.Concurrent.BlockingCollection<string>(8);
   Task.Run(()=>{try{while(true)responses.Add(Receive(input));}catch{Environment.Exit(0);}});
   string name=Name(Process.GetCurrentProcess().Id);
   using(var map=System.IO.MemoryMappedFiles.MemoryMappedFile.CreateNew(name,1048580))
   using(var incoming=new System.Threading.EventWaitHandle(false,System.Threading.EventResetMode.AutoReset,name+"_in"))
   using(var outgoing=new System.Threading.EventWaitHandle(false,System.Threading.EventResetMode.AutoReset,name+"_out")){
    while(incoming.WaitOne()){
     try{
      var request=Get(map);
      var req=Read<Dictionary<string,object>>(request);
      if(!req.ContainsKey("nonce") || !new[]{"list","focus","paste","reserve","fill","plan","chunk","upload","apply","verify","exportBook","exportEnd"}.Contains((string)req["op"]))continue;
      Send(output,request);
      string reply;
      while(responses.TryTake(out reply,opTimeout(req))){
       if(Read<Reply>(reply).nonce==(string)req["nonce"]){Put(map,reply);outgoing.Set();break;}
      }
     } catch{}
    }
   }
  }
#else
  static Reply Ask(int pid, string op, Tab t, string gid,string marker="",string nameToUse=""){
   string name=Name(pid);
   try{
    using(var map=System.IO.MemoryMappedFiles.MemoryMappedFile.OpenExisting(name))
    using(var incoming=System.Threading.EventWaitHandle.OpenExisting(name+"_in"))
    using(var outgoing=System.Threading.EventWaitHandle.OpenExisting(name+"_out"))
    using(var gate=new System.Threading.Mutex(false,name+"_lock")){
     try{if(!gate.WaitOne(op=="list"?900:5500))return new Reply{error="busy"};}catch(System.Threading.AbandonedMutexException){}
     try{
      string nonce=Guid.NewGuid().ToString("N");outgoing.Reset();
      Put(map,Json(new{op,nonce,tab=t.tab,book=t.book,newGid=gid,marker=marker,name=nameToUse,expectedTitle=t.title}));incoming.Set();
      if(outgoing.WaitOne(op=="list"||op=="focus"?4600:op=="upload"||op=="apply"||op=="exportBook"?46000:16000)){
       var r=Read<Reply>(Get(map));Put(map,"{}"); if(r.nonce==nonce)return r;
      }
     }finally{gate.ReleaseMutex();}
    }
   }catch{}return new Reply();
  }
  internal static Reply Stage(Tab t,string op,string gid,string marker,string title){return Ask(t.pid,op,t,gid,marker,title);}
  internal static Reply Paste(Tab t, string marker,string title){if(t.Manual)return new Reply{error=SheetWindows.Focus(t)?"window":"windowLost"};return Ask(t.pid,"paste",t,"",marker,title);}
  internal static bool MatchesBrowser(bool edge,string browser){
   return browser==(edge?"edge":"other");
  }
  internal static string ProbeBrowser(bool edge){
   bool other=false;string fallback="";
   foreach(var proc in Process.GetProcessesByName("SheetBridgeHost")){
    using(proc){
     var reply=Ask(proc.Id,"list",new Tab(),"");
     if(reply.tabs==null)continue;
     if(!MatchesBrowser(edge,reply.browser)){other=true;continue;}
     if(reply.version=="4.7.0")return reply.version;
     fallback=reply.version??"old";
    }
   }
   return fallback!=""?fallback:other?"other":"";
  }
  internal static volatile string Status="Поиск таблиц…";
  internal static Tab[] Tabs(string receiver="",string destination=""){
   int hosts=0,connected=0;
   var tabs=new List<Tab>();
   foreach(var proc in Process.GetProcessesByName("SheetBridgeHost")){
    using(proc){
     hosts++;var r=Ask(proc.Id,"list",new Tab(),"",receiver,destination);if(r.tabs!=null)connected++;
     foreach(var t in r.tabs??new Tab[0]){
      if(!Regex.IsMatch(t.book??"","^[a-zA-Z0-9_-]+$"))continue;
      t.pid=proc.Id;tabs.Add(t);
     }
    }
   }Status=hosts==0?"Нет связи с расширением браузера":connected==0?"Расширение не отвечает":tabs.Count==0?"Расширение подключено, таблиц нет":"Вкладок найдено: "+tabs.Count;
   var result=tabs.OrderByDescending(t=>t.active).ThenByDescending(t=>t.time).ToArray();
#if TEST
   return result;
#else
   return SheetWindows.Supplement(result);
#endif
  }
  internal static bool Focus(Tab t,string gid){
   if(t.Manual)return SheetWindows.Focus(t);
   if(t.pid!=0 && Ask(t.pid,"focus",t,gid).ok)return true;
   if(t.pid!=0 && gid=="")return false;
   Process.Start("https://docs.google.com/spreadsheets/d/"+t.book+"/edit"+(gid.Length>0?"#gid="+gid:""));return true;
  }
#endif
 }
}
