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
  static void Write(string path,string key,object val){using(var k=Registry.CurrentUser.CreateSubKey(path))k.SetValue(key,val);}
  // COM loads by CodeBase. Keep the copy used by any running Excel process intact.
  static string dllName="SheetBridge.dll";
  static void Extract(){
   var assembly=Assembly.GetExecutingAssembly();
   foreach(string file in files){
    using(var stream=assembly.GetManifestResourceStream("Payload."+Path.GetFileName(file))){
     if(stream==null||stream.Length==0)throw new IOException("Повреждён установщик: "+file);
    }
   }
   Directory.CreateDirectory(Path.Combine(dest,"Browser"));
   foreach(string file in files){
    string target=Path.Combine(dest,file=="SheetBridge.dll"?dllName:file);
    if(file=="Example.xlsx"&&File.Exists(target))continue;
    using(var stream=assembly.GetManifestResourceStream("Payload."+Path.GetFileName(file)))
    using(var output=File.Open(target,FileMode.Create,FileAccess.Write,FileShare.None)){stream.CopyTo(output);}
   }
   string own=assembly.Location,copy=Path.Combine(dest,"Setup.exe");
   if(!String.Equals(own,copy,StringComparison.OrdinalIgnoreCase))File.Copy(own,copy,true);
  }
  static void Install(){
   Extract();
   string dll=Path.Combine(dest,dllName),manifest=Path.Combine(dest,"host.json");
   File.WriteAllText(manifest,Wire.Json(new{name="ru.sheetbridge.tabs",description="SheetBridge for Excel",path=Path.Combine(dest,"SheetBridgeHost.exe"),type="stdio",allowed_origins=new[]{"chrome-extension://"+Wire.Id+"/"}}),new UTF8Encoding(false));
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
   foreach(string path in new[]{Excel,Chrome,Edge,Yandex,Chromium,App,Root})Registry.CurrentUser.DeleteSubKeyTree(path,false);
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
    string intro="SheetBridge 4.4   /   Excel ↔ Google Таблицы\n\nНадстройка для Excel и подключение к Яндекс Браузеру, Chrome и Edge. Установка только для текущего пользователя. Открывать приложение для переноса не потребуется.\n\n"+dest+"\n\nЗакройте приложение SheetBridge и временно выключите его расширение в браузере. В уже открытом Excel новая версия появится после перезапуска.";
    var answer=MessageBox.Show(intro+(installed?"\n\nДа — обновить. Нет — отключить и удалить регистрацию.":"\n\nУстановить приложение и надстройку?"),"SheetBridge",installed?MessageBoxButtons.YesNoCancel:MessageBoxButtons.OKCancel,MessageBoxIcon.Information);
    if(answer==DialogResult.Cancel)return;
    if(Process.GetProcessesByName("EXCEL").Length>0){
     if(answer==DialogResult.No)throw new Exception("Для удаления надстройки закройте Excel.");
     dllName="SheetBridge-4.4-"+Guid.NewGuid().ToString("N").Substring(0,12)+".dll";
    }
    if(answer==DialogResult.No){
     if(MessageBox.Show("Отключить надстройку и удалить локальные данные входа? Копии книг и экспорты останутся на диске.","SheetBridge",MessageBoxButtons.OKCancel)!=DialogResult.OK)return;
     Remove();
     MessageBox.Show("Регистрация и локальные данные входа удалены. Удалите расширение в браузере. После закрытия браузера можно удалить файлы программы в "+dest+". Сохраните нужные копии из Backups и Exports.","SheetBridge");
     return;
    }
    if(Process.GetProcessesByName("SheetBridgeApp").Length>0||Process.GetProcessesByName("SheetBridgeHost").Length>0)throw new Exception("Закройте SheetBridge и временно выключите его расширение в браузере. Повторите установку.");
    Install();
    MessageBox.Show("SheetBridge 4.4 установлен. Откройте chrome://extensions/ в Chrome или browser://extensions/ в Яндекс Браузере. Загрузите распакованное расширение из папки Browser в каталоге SheetBridge, или обновите его. Если расширение уже установлено, включите его и нажмите на значок перезагрузки. Затем откройте Excel.","SheetBridge");
    // The Excel add-in runs on Excel startup. There is no need to run a second UI.
    
    if(!installed)Process.Start("explorer.exe","\""+Path.Combine(dest,"Browser")+"\"");
   }catch(Exception e){MessageBox.Show(e.Message,"SheetBridge",MessageBoxButtons.OK,MessageBoxIcon.Error);}
  }
 }
}
