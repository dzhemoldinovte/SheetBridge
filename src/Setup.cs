using Microsoft.Win32;
using System;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;
using System.Reflection;
using System.Collections.Generic;
using System.Linq;
namespace SheetBridge {
 internal static class Setup {
  const string Cls="{452FDD1E-2707-4F03-B6D1-B013D9D4723D}",Prog="SheetBridge.Connect";
  const string Root=@"Software\Classes\CLSID\"+Cls,App=@"Software\Classes\"+Prog,Excel=@"Software\Microsoft\Office\Excel\Addins\"+Prog;
  const string Chrome=@"Software\Google\Chrome\NativeMessagingHosts\ru.sheetbridge.tabs",Edge=@"Software\Microsoft\Edge\NativeMessagingHosts\ru.sheetbridge.tabs";
  const string Yandex=@"Software\Yandex\YandexBrowser\NativeMessagingHosts\ru.sheetbridge.tabs",Chromium=@"Software\Chromium\NativeMessagingHosts\ru.sheetbridge.tabs";
  static string dest{get{return Wire.Home;}}
  static string[] files={"SheetBridge.dll","SheetBridgeApp.exe","SheetBridgeHost.exe","Guide.html","Browser\\manifest.json","Browser\\worker.js","Browser\\panel.html","Browser\\panel.js","Example.xlsx"};
  static RegistryView[] Views(){
   return Environment.Is64BitOperatingSystem?new[]{RegistryView.Registry32,RegistryView.Registry64}:new[]{RegistryView.Registry32};
  }
  // No changes to Excel or browser settings outside the current user's SheetBridge keys.
  static readonly Stack<Action> undo=new Stack<Action>();
  static void Write(string path,string key,object val){
   foreach(var view in Views()){
#if SETUP_TEST
    SetupTest.Record(view,path,key,val,undo);
#else
    using(var hive=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view)){
     bool created;
     using(var oldKey=hive.OpenSubKey(path))created=oldKey==null;
     using(var k=hive.CreateSubKey(path)){
      object old=k.GetValue(key,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
      var kind=old==null?RegistryValueKind.None:k.GetValueKind(key);
      if(Object.Equals(old,val))continue;
      undo.Push(()=>{
       using(var root=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view)){
        bool empty;
        using(var sub=root.OpenSubKey(path,true)){
         if(sub==null)return;
         var now=sub.GetValue(key,null,RegistryValueOptions.DoNotExpandEnvironmentNames);
         if(!Object.Equals(now,val))return;
         if(old==null)sub.DeleteValue(key,false);else sub.SetValue(key,old,kind);
         empty=sub.ValueCount==0&&sub.SubKeyCount==0;
        }
        if(created&&empty)root.DeleteSubKey(path,false);
       }
      });
      k.SetValue(key,val);
      if(!Object.Equals(k.GetValue(key),val))throw new IOException("Не удалось проверить регистрацию "+view+" — "+path);
     }
    }
#endif
   }
  }
  static string hostName="SheetBridgeHost.exe";
  // COM loads by CodeBase. Keep the copy used by any running Excel process intact.
  static string dllName="SheetBridge.dll";
  static void SaveBytes(string target,byte[] bytes){
   string temp=target+"."+Guid.NewGuid().ToString("N")+".tmp";
   try{
    using(var f=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))f.Write(bytes,0,bytes.Length);
    if(File.Exists(target))File.Replace(temp,target,null);else File.Move(temp,target);
   }finally{if(File.Exists(temp))File.Delete(temp);}
  }
  static void Put(string target,byte[] bytes){
   if(File.Exists(target)&&(File.GetAttributes(target)&FileAttributes.ReparsePoint)!=0)
    throw new IOException("Проверьте ссылку в папке установки: "+target);
   if(File.Exists(target)&&new FileInfo(target).Length>32*1024*1024)
    throw new IOException("Неожиданный размер существующего файла: "+target);
   byte[] previous=File.Exists(target)?File.ReadAllBytes(target):null;
   if(previous!=null&&previous.SequenceEqual(bytes))return;
   SaveBytes(target,bytes);
   undo.Push(()=>{
    if(File.Exists(target)&&!File.ReadAllBytes(target).SequenceEqual(bytes))
     throw new IOException("Файл изменился после записи: "+target);
    if(previous==null)File.Delete(target);else SaveBytes(target,previous);
   });
   if(!File.ReadAllBytes(target).SequenceEqual(bytes))throw new IOException("Не удалось проверить "+target);
  }
  static void EnsureFolder(string path){
   bool existed=Directory.Exists(path);
   var dir=Directory.CreateDirectory(path);
   if((dir.Attributes&FileAttributes.ReparsePoint)!=0)throw new IOException("Папка установки является ссылкой: "+path);
   if(!existed)undo.Push(()=>{if(Directory.Exists(path)&&!Directory.EnumerateFileSystemEntries(path).Any())Directory.Delete(path,false);});
  }
  static void Extract(){
   var assembly=Assembly.GetExecutingAssembly();
   foreach(string file in files){
    using(var stream=assembly.GetManifestResourceStream("Payload."+Path.GetFileName(file))){
     if(stream==null||stream.Length==0)throw new IOException("Повреждён установщик: "+file);
    }
   }
   EnsureFolder(dest);
   EnsureFolder(Path.Combine(dest,"Browser"));
   EnsureFolder(Path.GetDirectoryName(Path.Combine(dest,hostName)));
   foreach(string file in files){
    string target=Path.Combine(dest,file=="SheetBridge.dll"?dllName:file=="SheetBridgeHost.exe"?hostName:file);
    if(file=="Example.xlsx"&&File.Exists(target))continue;
    using(var stream=assembly.GetManifestResourceStream("Payload."+Path.GetFileName(file)))
     using(var output=new MemoryStream()){stream.CopyTo(output);Put(target,output.ToArray());}
   }
   string own=assembly.Location,copy=Path.Combine(dest,"Setup.exe");
   if(!String.Equals(own,copy,StringComparison.OrdinalIgnoreCase))Put(copy,File.ReadAllBytes(own));
  }
  static void Register(){
   Extract();
   string dll=Path.Combine(dest,dllName),manifest=Path.Combine(dest,"host.json");
   var json=Wire.Json(new{name="ru.sheetbridge.tabs",description="SheetBridge for Excel",path=Path.Combine(dest,hostName),type="stdio",allowed_origins=Wire.Origins()});
   Put(manifest,Encoding.UTF8.GetBytes(json));
   var name=AssemblyName.GetAssemblyName(dll);
   Write(Root,"",Prog);Write(Root+@"\ProgId","",Prog);
   Write(App,"","SheetBridge");Write(App+@"\CLSID","",Cls);
   string svr=Root+@"\InprocServer32";
   Write(svr,"","mscoree.dll");Write(svr,"ThreadingModel","Both");
   foreach(string k in new[]{svr,svr+"\\"+name.Version}){
    Write(k,"Class",Prog);Write(k,"Assembly",name.FullName);Write(k,"RuntimeVersion","v4.0.30319");Write(k,"CodeBase",new Uri(dll).AbsoluteUri);
   }
   Write(Excel,"FriendlyName","SheetBridge");Write(Excel,"Description","Перенос листов между Excel и Google Таблицами");
   Write(Excel,"LoadBehavior",3);Write(Chrome,"",manifest);Write(Edge,"",manifest);Write(Yandex,"",manifest);Write(Chromium,"",manifest);
   foreach(string file in files){
    string target=Path.Combine(dest,file=="SheetBridge.dll"?dllName:file=="SheetBridgeHost.exe"?hostName:file);
    if(!File.Exists(target))throw new IOException("Отсутствует "+target+". Проверьте журнал защиты Windows.");
   }
  }
  internal static void Install(){
   try{
    Register();
    undo.Clear();
   }catch(Exception e){
    var failures=new List<string>();
    while(undo.Count>0)try{undo.Pop()();}catch(Exception failure){failures.Add(failure.Message);}
    throw new IOException("Установка не завершена. "+e.Message+"\n"+
     (failures.Count==0?"Изменения отменены.":"Не удалось полностью отменить изменения. "+String.Join(" ",failures))+
     "\nЗакройте Excel и SheetBridge. Проверьте доступ к папке и журнал защиты Windows.",e);
   }
#if !SETUP_TEST
   try{
    dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
    dynamic link=shell.CreateShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),"SheetBridge.lnk"));
    link.TargetPath=Path.Combine(dest,"SheetBridgeApp.exe");link.WorkingDirectory=dest;link.Description="Перенос листов между Excel и Google Таблицами";link.Save();
   }catch{}
#endif
  }
  static void Remove(){
   foreach(var view in Views())using(var hive=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view))
    foreach(string path in new[]{Excel,Chrome,Edge,Yandex,Chromium,App,Root})hive.DeleteSubKeyTree(path,false);
   try{EdgeStart.Remove();}catch(Exception e){MessageBox.Show(e.Message,"Автозапуск Edge");}
   Auth.Forget();
   try{
    string file=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),"SheetBridge.lnk");
    dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
    if(File.Exists(file)&&String.Equals((string)shell.CreateShortcut(file).TargetPath,Path.Combine(dest,"SheetBridgeApp.exe"),StringComparison.OrdinalIgnoreCase))File.Delete(file);
   }catch{}
   foreach(string s in new[]{"desktop.json","host.json"})File.Delete(Path.Combine(dest,s));
  }
  static void Configure(){
    dllName="SheetBridge.dll";hostName="SheetBridgeHost.exe";
    if(Process.GetProcessesByName("EXCEL").Length>0)
     dllName="SheetBridge-4.7-"+Guid.NewGuid().ToString("N").Substring(0,12)+".dll";
    using(var runtime=Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full")){
     if(runtime==null||Convert.ToInt32(runtime.GetValue("Release",0))<378389)throw new Exception("Для SheetBridge нужен .NET Framework 4.5 или новее. Установите доступную для Windows версию через обновления Microsoft.");
    }
    if(Process.GetProcessesByName("SheetBridgeApp").Length>0)throw new Exception("Закройте окно SheetBridge и повторите установку.");
    if(Process.GetProcessesByName("SheetBridgeHost").Length>0)
     hostName=Path.Combine("Host-4.7-"+Guid.NewGuid().ToString("N").Substring(0,8),"SheetBridgeHost.exe");
    Install();
  }
  static void Unregister(){
   if(Process.GetProcessesByName("EXCEL").Length>0)throw new Exception("Сохраните книги и закройте Excel, затем повторите удаление.");
   Remove();
   MessageBox.Show("Регистрация удалена. Удалите расширение в браузере. Сохраните нужные копии из Backups и Exports перед удалением папки "+dest+".","SheetBridge");
  }
  [STAThread]static void Main(){
   try{
    bool acquired;
    using(var gate=new System.Threading.Mutex(true,@"Local\SheetBridge_Setup",out acquired)){
    if(!acquired){MessageBox.Show("Установщик SheetBridge уже открыт.","SheetBridge");return;}
    Application.EnableVisualStyles();
    bool installed;
    using(var key=Registry.CurrentUser.OpenSubKey(Excel)){installed=key!=null;}
    using(var page=new Welcome(Configure,installed?(Action)Unregister:null)){
     if(page.ShowDialog()==DialogResult.OK)Process.Start(Path.Combine(dest,"SheetBridgeApp.exe"));
    }
    }
   }catch(Exception e){MessageBox.Show(e.Message,"SheetBridge",MessageBoxButtons.OK,MessageBoxIcon.Error);}
  }
 }
}
