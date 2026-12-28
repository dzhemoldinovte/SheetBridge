using Microsoft.Win32;
using System;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;
using System.Reflection;
namespace SheetBridge {
 internal static class Setup {
  const string Cls="{452FDD1E-2707-4F03-B6D1-B013D9D4723D}",Prog="SheetBridge.Connect";
  const string Root=@"Software\Classes\CLSID\"+Cls,App=@"Software\Classes\"+Prog,Excel=@"Software\Microsoft\Office\Excel\Addins\"+Prog;
  const string Chrome=@"Software\Google\Chrome\NativeMessagingHosts\ru.sheetbridge.tabs",Edge=@"Software\Microsoft\Edge\NativeMessagingHosts\ru.sheetbridge.tabs";
  const string Yandex=@"Software\Yandex\YandexBrowser\NativeMessagingHosts\ru.sheetbridge.tabs",Chromium=@"Software\Chromium\NativeMessagingHosts\ru.sheetbridge.tabs";
  static string dest=Wire.Home;
  static string[] files={"SheetBridge.dll","SheetBridgeApp.exe","SheetBridgeHost.exe","Guide.html","Browser\\manifest.json","Browser\\worker.js","Browser\\panel.html","Browser\\panel.js","Example.xlsx"};
  static RegistryView[] Views(){
   return Environment.Is64BitOperatingSystem?new[]{RegistryView.Registry32,RegistryView.Registry64}:new[]{RegistryView.Registry32};
  }
  static void Write(string path,string key,object val){
   foreach(var view in Views()){
    using(var hive=RegistryKey.OpenBaseKey(RegistryHive.CurrentUser,view))
    using(var k=hive.CreateSubKey(path)){
     k.SetValue(key,val);
     if(!Object.Equals(k.GetValue(key),val))throw new IOException("Не удалось проверить регистрацию "+view+" — "+path);
    }
   }
  }
  static string hostName="SheetBridgeHost.exe";
  // COM loads by CodeBase. Keep the copy used by any running Excel process intact.
  static string dllName="SheetBridge.dll";
  static void ReplaceFile(string target,Action<Stream> fill){
   string temp=target+"."+Guid.NewGuid().ToString("N")+".tmp";
   try{
    using(var output=File.Open(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))fill(output);
    if(File.Exists(target))File.Replace(temp,target,null);else File.Move(temp,target);
   }finally{if(File.Exists(temp))File.Delete(temp);}
  }
  static void Extract(){
   var assembly=Assembly.GetExecutingAssembly();
   foreach(string file in files){
    using(var stream=assembly.GetManifestResourceStream("Payload."+Path.GetFileName(file))){
     if(stream==null||stream.Length==0)throw new IOException("Повреждён установщик: "+file);
    }
   }
   Directory.CreateDirectory(Path.Combine(dest,"Browser"));
   Directory.CreateDirectory(Path.GetDirectoryName(Path.Combine(dest,hostName)));
   foreach(string file in files){
    string target=Path.Combine(dest,file=="SheetBridge.dll"?dllName:file=="SheetBridgeHost.exe"?hostName:file);
    if(file=="Example.xlsx"&&File.Exists(target))continue;
    using(var stream=assembly.GetManifestResourceStream("Payload."+Path.GetFileName(file)))
     ReplaceFile(target,output=>stream.CopyTo(output));
   }
   string own=assembly.Location,copy=Path.Combine(dest,"Setup.exe");
   if(!String.Equals(own,copy,StringComparison.OrdinalIgnoreCase))using(var input=File.OpenRead(own))ReplaceFile(copy,output=>input.CopyTo(output));
  }
  static void Install(){
   Extract();
   string dll=Path.Combine(dest,dllName),manifest=Path.Combine(dest,"host.json");
   var json=Wire.Json(new{name="ru.sheetbridge.tabs",description="SheetBridge for Excel",path=Path.Combine(dest,hostName),type="stdio",allowed_origins=Wire.Origins()});
   ReplaceFile(manifest,output=>{var data=Encoding.UTF8.GetBytes(json);output.Write(data,0,data.Length);});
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
   try{
    dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
    dynamic link=shell.CreateShortcut(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),"SheetBridge.lnk"));
    link.TargetPath=Path.Combine(dest,"SheetBridgeApp.exe");link.WorkingDirectory=dest;link.Description="Перенос листов между Excel и Google Таблицами";link.Save();
   }catch{}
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
  [STAThread]static void Main(){
   try{
    Application.EnableVisualStyles();
    bool installed;
    using(var key=Registry.CurrentUser.OpenSubKey(Excel)){installed=key!=null;}
    string intro="SheetBridge 4.6   /   Excel ↔ Google Таблицы\n\nПрограмма настроит надстройку Excel и подключение к Edge, Chrome и Яндекс Браузеру для текущего пользователя. Закройте окно SheetBridge перед обновлением. Открытые книги останутся на месте.\n\nПосле установки откроется приложение. Для первого подключения подтвердите расширение в браузере. Если Excel открыт, перезапустите его после сохранения работы.\n\n"+dest;
    var answer=MessageBox.Show(intro+(installed?"\n\nДа — обновить. Нет — отключить и удалить регистрацию.":"\n\nУстановить приложение и надстройку?"),"SheetBridge",installed?MessageBoxButtons.YesNoCancel:MessageBoxButtons.OKCancel,MessageBoxIcon.Information);
    if(answer==DialogResult.Cancel)return;
    if(Process.GetProcessesByName("EXCEL").Length>0){
     if(answer==DialogResult.No)throw new Exception("Для удаления надстройки закройте Excel.");
     dllName="SheetBridge-4.6-"+Guid.NewGuid().ToString("N").Substring(0,12)+".dll";
    }
    if(answer==DialogResult.No){
     if(MessageBox.Show("Отключить надстройку и удалить локальные данные входа? Копии книг и экспорты останутся на диске.","SheetBridge",MessageBoxButtons.OKCancel)!=DialogResult.OK)return;
     Remove();
     MessageBox.Show("Регистрация и локальные данные входа удалены. Удалите расширение в браузере. После закрытия браузера можно удалить файлы программы в "+dest+". Сохраните нужные копии из Backups и Exports.","SheetBridge");
     return;
    }
    using(var runtime=Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full")){
     if(runtime==null||Convert.ToInt32(runtime.GetValue("Release",0))<378389)throw new Exception("Для SheetBridge нужен .NET Framework 4.5 или новее. Установите доступную для Windows версию через обновления Microsoft.");
    }
    if(Process.GetProcessesByName("SheetBridgeApp").Length>0)throw new Exception("Закройте окно SheetBridge и повторите установку.");
    if(Process.GetProcessesByName("SheetBridgeHost").Length>0)
     hostName=Path.Combine("Host-4.6-"+Guid.NewGuid().ToString("N").Substring(0,8),"SheetBridgeHost.exe");
    Install();
    Process.Start(Path.Combine(dest,"SheetBridgeApp.exe"));
   }catch(Exception e){
    string note=e is UnauthorizedAccessException?"Нет прав для записи файлов или регистрации надстройки. Обратитесь к администратору.":e is IOException?"Не удалось обновить файлы. Сохраните работу, закройте Excel и SheetBridge, проверьте свободное место и повторите установку.":"";
    MessageBox.Show(note+"\n"+e.Message,"SheetBridge",MessageBoxButtons.OK,MessageBoxIcon.Error);
   }
  }
 }
}
