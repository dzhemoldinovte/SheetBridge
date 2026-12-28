using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Win32;
using System.Text.RegularExpressions;

namespace SheetBridge {
 // A user-selected shortcut to the normal installed Edge. No browser flags
 // other than the name of a local profile. No edits to browser settings.
 internal static class EdgeStart {
  const string Label="SheetBridge — Microsoft Edge";
  const string Policy=@"Software\Policies\Microsoft\Edge";
  static string StartupFile(){
   string dir=Environment.GetFolderPath(Environment.SpecialFolder.Startup);
   if(String.IsNullOrEmpty(dir)||!Directory.Exists(dir))throw new IOException("Не найдена папка автозагрузки Windows.");
   return Path.Combine(dir,Label+".lnk");
  }
  static string Root{get{return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),@"Microsoft\Edge\User Data");}}
  internal static bool Valid(string name){
   return name!=null&&Regex.IsMatch(name,@"\A(?:Default|Profile [0-9]{1,6})\z");
  }
  internal static string Args(string name){
   if(!Valid(name))throw new ArgumentException("Выберите обычный профиль Edge.");
   return "--profile-directory=\""+name+"\"";
  }
  internal static string[] Profiles(){
   if(!Directory.Exists(Root))return new string[0];
   return Directory.EnumerateDirectories(Root).Select(p=>Path.GetFileName(p)).Where(Valid).OrderBy(n=>n).ToArray();
  }
  internal static string Binary(){
   foreach(var area in new[]{Environment.SpecialFolder.ProgramFilesX86,Environment.SpecialFolder.ProgramFiles,Environment.SpecialFolder.LocalApplicationData}){
    string dir=Environment.GetFolderPath(area);if(String.IsNullOrEmpty(dir))continue;
    string exe=Path.Combine(dir,@"Microsoft\Edge\Application\msedge.exe");
    if(File.Exists(exe))return exe;
   }
   throw new IOException("Не найден установленный Microsoft Edge.");
  }
  internal static bool Temporary(){
   foreach(var hive in new[]{Registry.LocalMachine,Registry.CurrentUser})
    using(var key=hive.OpenSubKey(Policy))if(key!=null&&Object.Equals(key.GetValue("ForceEphemeralProfiles"),1))return true;
   return false;
  }
  static dynamic Shortcut(string path){
   dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
   return shell.CreateShortcut(path);
  }
  internal static string Current(){
   string path=StartupFile();
   if(!File.Exists(path))return "";
   dynamic shortcut=Shortcut(path);
   string args=shortcut.Arguments;
   var match=Regex.Match(args??"","\\A--profile-directory=\"([^\"]+)\"\\z");
   if((string)shortcut.Description!=Label||!String.Equals(Path.GetFileName((string)shortcut.TargetPath),"msedge.exe",StringComparison.OrdinalIgnoreCase)||!match.Success||!Valid(match.Groups[1].Value))
    throw new IOException("Обнаружен другой ярлык с таким именем. Он оставлен без изменений.");
   return match.Groups[1].Value;
  }
  internal static void Remove(){
   if(Current()!="")File.Delete(StartupFile());
  }
  internal static void Enable(string profile){
   if(Temporary())throw new Exception("Windows использует временные профили Edge. Проверьте ForceEphemeralProfiles с администратором.");
   if(!Valid(profile)||!Profiles().Contains(profile))throw new Exception("Профиль не найден. Откройте нужный профиль в Edge.");
   Current();
   string exe=Binary();
   dynamic shortcut=Shortcut(StartupFile());
   shortcut.TargetPath=exe;shortcut.Arguments=Args(profile);
   shortcut.WorkingDirectory=Path.GetDirectoryName(exe);shortcut.Description=Label;
   shortcut.Save();
   if(Current()!=profile)throw new IOException("Не удалось проверить ярлык в автозагрузке.");
  }
  internal static string Report(){
   try{
    string name=Current();
    string info=name==""?"Ярлык автозапуска Edge не настроен.":"Ярлык Edge — "+name+(Profiles().Contains(name)?".":" (папка не найдена).");
    if(Temporary())info+="\nОбнаружена политика временных профилей ForceEphemeralProfiles. Обратитесь к администратору.";
    return info;
   }catch(Exception e){return e.Message;}
  }
  internal static void Show(IWin32Window owner){
   using(var form=new Form()){
    form.Text="SheetBridge   •   Автозапуск Edge";
    form.Font=new Font("Segoe UI",10);form.ClientSize=new Size(525,359);
    form.BackColor=Color.White;form.ForeColor=Color.FromArgb(22,51,55);
    form.StartPosition=FormStartPosition.CenterParent;form.FormBorderStyle=FormBorderStyle.FixedDialog;
    form.MaximizeBox=form.MinimizeBox=false;
    form.Controls.Add(new Label{Left=22,Top=18,Width=480,Height=54,Font=new Font("Segoe UI",13,FontStyle.Bold),Text="Открывать Edge при входе в Windows"});
    form.Controls.Add(new Label{Left=24,Top=64,Width=478,Height=86,Text="В окне Edge с установленным SheetBridge откройте edge://version. В строке «Путь к профилю» посмотрите последнюю папку, например Default или Profile 1. Выберите её ниже."});
    var list=new ComboBox{Left=24,Top=155,Width=476,DropDownStyle=ComboBoxStyle.DropDownList};
    string[] profiles=Profiles();list.Items.AddRange(profiles);
    string current=Current();
    list.SelectedIndex=current==""&&profiles.Length==1?0:Array.IndexOf(profiles,current);
    form.Controls.Add(list);
    bool temp=Temporary();
    var note=new Label{Left=24,Top=199,Width=476,Height=86,Text=temp?"Включены временные профили. Администратору нужно проверить ForceEphemeralProfiles на странице edge://policy.":profiles.Length==0?"Стандартные профили не найдены. Проверьте путь в edge://version.":Report()+" Это обычный ярлык Edge. Исчезнувшее расширение потребуется один раз подключить в выбранном профиле."};
    form.Controls.Add(note);
    var off=new Button{Left=24,Top=295,Width=163,Height=40,Text="Убрать ярлык",Enabled=current!=""};
    var save=new Button{Left=262,Top=295,Width=238,Height=40,Text="Включить автозапуск",BackColor=Color.FromArgb(0,104,82),ForeColor=Color.White,FlatStyle=FlatStyle.Flat,Enabled=!temp&&list.SelectedIndex>=0};
    list.SelectedIndexChanged+=(a,b)=>save.Enabled=!temp&&list.SelectedIndex>=0;
    off.Click+=(a,b)=>{try{Remove();form.Close();}catch(Exception e){note.Text=e.Message;}};
    save.Click+=(a,b)=>{try{Enable((string)list.SelectedItem);form.Close();}catch(Exception e){note.Text=e.Message;}};
    form.Controls.Add(off);form.Controls.Add(save);form.ShowDialog(owner);
   }
  }
 }
}
