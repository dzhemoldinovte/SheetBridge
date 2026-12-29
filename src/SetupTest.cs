using Microsoft.Win32;
using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
namespace SheetBridge {
 internal static class SetupTest {
  static int count,failOn;
  static Dictionary<string,object> values=new Dictionary<string,object>();
  internal static void Record(RegistryView view,string path,string key,object val,Stack<Action> undo){
   if(++count==failOn)throw new IOException("Registration blocked");
   string id=view+"|"+path+"|"+key;
   object old;bool exists=values.TryGetValue(id,out old);
   undo.Push(()=>{if(exists)values[id]=old;else values.Remove(id);});
   values[id]=val;
  }
  static void Assert(bool valid,string label){
   if(!valid)throw new Exception(label);
   Console.WriteLine("OK "+label);
  }
  static bool Rejected(){
   try{Setup.Install();return false;}catch(IOException ex){return ex.Message.Contains("Изменения отменены");}
  }
  static void Main(){
   Wire.Home=Path.Combine(Path.GetTempPath(),"Тест установки "+Guid.NewGuid().ToString("N"));
   string home=Wire.Home,app=Path.Combine(home,"SheetBridgeApp.exe"),sample=Path.Combine(home,"Example.xlsx");
   Assert(!Wire.MatchesBrowser(false,"edge")&&!Wire.MatchesBrowser(true,"other")&&Wire.MatchesBrowser(false,"other")&&Wire.MatchesBrowser(true,"edge"),"browser selection");
   failOn=9;
   Assert(Rejected()&&!Directory.Exists(home)&&values.Count==0,"clean install rollback after registry failure");
   Directory.CreateDirectory(home);
   File.WriteAllText(app,"previous");File.WriteAllText(sample,"keep");
   using(File.Open(app,FileMode.Open,FileAccess.Read,FileShare.None))
    Assert(Rejected()&&!File.Exists(Path.Combine(home,"SheetBridge.dll")),"locked file rollback");
   count=0;failOn=12;
   Assert(Rejected()&&File.ReadAllText(app)=="previous"&&File.ReadAllText(sample)=="keep"&&values.Count==0,"update rollback and personal example preserved");
   failOn=0;Setup.Install();Setup.Install();
   var manifest=File.ReadAllText(Path.Combine(home,"host.json"));
   Assert(values.Values.Contains(3)&&values.Values.Contains(Path.Combine(home,"host.json"))&&Wire.Origins().All(m=>manifest.Contains(m))&&File.ReadAllText(sample)=="keep","install, reinstallation, COM and extension registration (mock registry)");
   foreach(string f in Directory.GetFiles(home,"*",SearchOption.AllDirectories))File.Delete(f);
   Directory.Delete(Path.Combine(home,"Browser"));Directory.Delete(home);
  }
 }
}
