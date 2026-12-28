using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Threading.Tasks;
using System.Xml.Linq;
using System.Diagnostics;
using System.Text.RegularExpressions;

namespace SheetBridge {
 [ComVisible(true),Guid("000C0351-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface IButtonEvents {
  [DispId(1)]void Click([MarshalAs(UnmanagedType.IDispatch)] object button,[In,Out,MarshalAs(UnmanagedType.VariantBool)]ref bool cancel);
 }
 [ComVisible(true),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(IButtonEvents))]
 public sealed class MenuSink:IButtonEvents,IDisposable {
  readonly object control;
  Action handler;
  System.Runtime.InteropServices.ComTypes.IConnectionPoint point;
  int cookie;
  internal MenuSink(object button,Action callback){
   control=button;handler=callback;
   var guid=typeof(IButtonEvents).GUID;
   ((System.Runtime.InteropServices.ComTypes.IConnectionPointContainer)control).FindConnectionPoint(ref guid,out point);
   point.Advise(this,out cookie);
  }
  public void Click(object button,ref bool cancel){
   cancel=true;
   if(handler!=null)handler();
  }
  public void Dispose(){
   handler=null;
   if(point!=null)try{point.Unadvise(cookie);}catch{}finally{point=null;}
   GC.KeepAlive(control);
  }
 }
 internal sealed class TargetAction {
  internal Tab Tab;
  internal bool Move;
  internal bool Import;
  internal string Key {get{return (Import?"import":Move?"move":"copy")+"_"+Tab.pid+"_"+Tab.tab+"_"+Tab.book;}}
  internal string Caption {
   get{
    string s=Regex.Replace(Tab.title??"","[\\p{Cc}\\p{Cf}]"," ").Trim();
    if(s.Length>62){int cut=Char.IsHighSurrogate(s[61])?61:62;s=s.Substring(0,cut)+"…";}
    if(Tab.Manual)return s.Replace("&","&&")+"   ·   XLSX";
    return (Tab.active?"●  ":"")+s.Replace("&","&&")+"   ·   …"+Tab.book.Substring(Math.Max(0,Tab.book.Length-7));
   }
  }
  internal static Tab[] Unique(Tab[] tabs){
   return tabs.Where(t=>t!=null&&!String.IsNullOrEmpty(t.book)).GroupBy(t=>t.book,StringComparer.Ordinal).Select(g=>g.First()).ToArray();
  }
  internal static string Label(bool move){return move?"Переместить в Google Таблицы":"Копировать в Google Таблицы";}
  internal static bool Matches(Tab before,Tab after){
   return before!=null&&after!=null&&before.pid==after.pid&&before.tab==after.tab&&before.book==after.book&&before.title==after.title;
  }
 }
 internal sealed partial class ExcelMenu:IDisposable {
  internal const string Prefix="SheetBridge.V3.";
  readonly object excel;
  readonly bool native;
  readonly Timer timer=new Timer{Interval=550};
  readonly List<object> top=new List<object>();
  readonly List<MenuSink> hooks=new List<MenuSink>();
  int handle;
  // Excel COM calls must stay on the menu's UI thread.
  string lastExport;
  void ShowExport(){
   try{
    if(!File.Exists(lastExport)){ShowStatus("Файл больше недоступен.",10);return;}
    Process.Start("explorer.exe","/select,\""+lastExport+"\"");
   }catch(Exception e){ShowStatus(e.Message,20);}
  }
  object priorStatus;
  string ownStatus;
  DateTime clearStatusAt;
  internal void ShowStatus(string message,int seconds=0){
   string value="SheetBridge  •  "+Regex.Replace(message??"","[\\p{Cc}\\p{Cf}]+"," ").Trim();
   if(value.Length>235)value=value.Substring(0,Char.IsHighSurrogate(value[234])?234:235)+"…";
   try{
    dynamic app=excel;
    object currentStatus=app.StatusBar;
    if(ownStatus==null||!Object.Equals(currentStatus,ownStatus))priorStatus=currentStatus;
    if(!Object.Equals(currentStatus,value))app.StatusBar=value;
    ownStatus=value;
    clearStatusAt=seconds==0?DateTime.MaxValue:DateTime.UtcNow.AddSeconds(seconds);
   }catch{}
  }
  internal void Problem(string message){
   ShowStatus(message,35);
   try{MessageBox.Show(new Window((int)((dynamic)excel).Hwnd),message,"SheetBridge",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
   catch{MessageBox.Show(message,"SheetBridge");}
  }
  internal void ClearStatus(){
   if(ownStatus==null)return;
   try{
    dynamic app=excel;
    if(Object.Equals((object)app.StatusBar,ownStatus)){
     // Excel may coerce a boxed Boolean to localized text on a late-bound assignment.
     if(priorStatus is string&&!String.IsNullOrEmpty((string)priorStatus))app.StatusBar=(string)priorStatus;
     else {
      app.StatusBar=false;
      if(app.StatusBar is string)app.StatusBar="";
     }
    }
    priorStatus=null;ownStatus=null;
   }catch{}
  }
  Action queued;
  readonly Dictionary<string,TargetAction> ribbon=new Dictionary<string,TargetAction>();
  Task<Tab[]> scan;
  Tab[] current=new Tab[0];
  string signature=null;
  DateTime due=DateTime.MinValue;
  bool disposed,busy;
  Action pending;
  internal bool Busy { get{return busy;} }
  internal bool Mounted {get{return top.Count==3;}}
  const string FromGoogle="Копировать из Google Таблиц";
  string receiver="";
  object receivingBook;
  internal string LastError="";
  internal ExcelMenu(object app,bool installed){
   excel=app;native=installed;
  }
  internal void Start(){
   if(timer.Enabled||disposed)return;
   timer.Tick+=Tick;timer.Start();Tick(null,null);
  }
  internal static bool Present(object app,bool installedOnly=false){
   dynamic controls=((dynamic)app).CommandBars["Ply"].Controls;
   int count=(int)controls.Count;
   for(int i=1;i<=count;i++){
    string tag=Convert.ToString(controls[i].Tag);
    if(tag==Prefix+"native.copy"||(!installedOnly&&tag==Prefix+"app.copy"))return true;
   }
   return false;
  }
  void Tick(object sender,EventArgs args){
   if(disposed)return;
   if(ownStatus!=null&&DateTime.UtcNow>=clearStatusAt)ClearStatus();
   if(pending!=null){pending();return;}
   if(busy)return;
   if(queued!=null){var task=queued;queued=null;task();return;}
   try{
    int hwnd=(int)((dynamic)excel).Hwnd;
    if(hwnd!=handle){ClearControls();signature=null;handle=hwnd;}
    if(scan!=null&&scan.IsCompleted){
     Tab incoming=null;
     if(scan.Status==TaskStatus.RanToCompletion){
      current=TargetAction.Unique(scan.Result);
      incoming=scan.Result.FirstOrDefault(t=>t.incoming!=null&&t.incoming.Length>0);
     }
     else{var error=scan.Exception;current=new Tab[0];}
     scan=null;due=DateTime.UtcNow.AddSeconds(4);
     string sig=Wire.Status+"|"+String.Join("|",current.Select(t=>new TargetAction{Tab=t}.Key+":"+t.title+":"+t.active));
     if(sig!=signature||!Mounted){Rebuild(current);signature=sig;}
     if(incoming!=null){
      if(Object.ReferenceEquals(receivingBook,(object)((dynamic)excel).ActiveWorkbook)&&receiver==incoming.destination)
       Receive(incoming,incoming.incoming);
      else ShowStatus("Активная книга изменилась. Выберите получателя заново.",20);
      return;
     }
    }
    if(scan==null&&DateTime.UtcNow>=due){
     object book=((dynamic)excel).ActiveWorkbook;
     if(!Object.ReferenceEquals(book,receivingBook)){receivingBook=book;receiver=Guid.NewGuid().ToString("N");}
     string key=receiver, title=book==null?"":(string)((dynamic)book).Name;
     scan=Task.Run(()=>Wire.Tabs(key,title));
    }
    if(!Mounted&&String.IsNullOrEmpty(LastError))Rebuild(current);
   }catch(Exception e){LastError=e.Message;signature=null;due=DateTime.UtcNow.AddSeconds(3);}
  }
  internal void RequestRefresh(){
   signature=null;due=DateTime.MinValue;
  }
  void AddButton(object parent,string caption,Action action,bool group,string tag){
   dynamic b=((dynamic)parent).Controls.Add(1,Type.Missing,Type.Missing,Type.Missing,true);
   b.Caption=caption;b.Tag=Prefix+tag+"."+Guid.NewGuid().ToString("N");b.BeginGroup=group;
   if(action==null){b.Enabled=false;return;}
#if TEST
   if(b is TestControl){((TestControl)b).Fire=action;return;}
#endif
   hooks.Add(new MenuSink((object)b,delegate{
    if(disposed)return;
    if(busy||queued!=null){ShowStatus("Уже идёт перенос. Дождитесь его завершения.",8);return;}
    if(tag.StartsWith("copy_")||tag.StartsWith("move_")||tag.StartsWith("import_")){
     try{
      object original=((dynamic)excel).ActiveWorkbook;
      string[] selected=tag.StartsWith("import_")?null:Group(excel);
      queued=delegate{
       try{
        if(!Object.ReferenceEquals(original,(object)((dynamic)excel).ActiveWorkbook)||selected!=null&&!selected.SequenceEqual(Group(excel)))
         throw new Exception("С момента нажатия изменилась книга или выделение. Повторите выбор.");
        action();
       }catch(Exception e){Problem(TransferWindow.Friendly(e));}
      };
     }catch(Exception e){string reason=TransferWindow.Friendly(e);queued=()=>Problem(reason);}
    }else queued=action;
   }));
  }
  internal void Rebuild(Tab[] items){
   if(disposed||busy)return;
   current=items;
   dynamic ply=((dynamic)excel).CommandBars["Ply"];
   try{
    if(!Mounted){
     if(!native&&Present(excel))return;
     ClearControls();
     for(int i=ply.Controls.Count;i>=1;--i){
      dynamic old=ply.Controls[i];string tag=Convert.ToString(old.Tag);
      if(new[]{"native.copy","native.move","app.copy","app.move","native.import","app.import"}.Any(k=>tag==Prefix+k))old.Delete(true);
     }
     foreach(bool move in new[]{false,true}){
      dynamic root=ply.Controls.Add(10,Type.Missing,Type.Missing,move?2:1,true);
      top.Add((object)root);root.Tag=Prefix+(native?"native.":"app.")+(move?"move":"copy");
      root.Caption=TargetAction.Label(move);root.BeginGroup=false;
     }
     dynamic pull=ply.Controls.Add(10,Type.Missing,Type.Missing,3,true);
     top.Add((object)pull);pull.Tag=Prefix+(native?"native.":"app.")+"import";
     pull.Caption=FromGoogle;pull.BeginGroup=false;
    }
    ClearHooks();
    foreach(bool move in new[]{false,true}){
     string kind=move?"move":"copy";
     dynamic popup=top[move?1:0];
     for(int i=popup.Controls.Count;i>=1;--i)popup.Controls[i].Delete(true);
     if(items.Length==0)AddButton((object)popup,Wire.Status,null,false,kind+".empty");
     foreach(var t in items){
      var cmd=new TargetAction{Tab=t,Move=move};
      AddButton((object)popup,cmd.Caption,()=>Run(cmd),false,cmd.Key);
     }
     AddButton((object)popup,"Обновить список",RequestRefresh,true,kind+".refresh");
     if(lastExport!=null)AddButton((object)popup,"Показать XLSX для ручного импорта",ShowExport,false,kind+".export");
     AddButton((object)popup,"Другие способы переноса…",OpenOptions,false,kind+".options");
    }
    dynamic input=top[2];
    for(int i=input.Controls.Count;i>=1;--i)input.Controls[i].Delete(true);
    if(!items.Any(t=>!t.Manual))AddButton((object)input,"Откройте таблицу с расширением SheetBridge",null,false,"import.empty");
    foreach(var tab in items.Where(t=>!t.Manual)){
     var a=new TargetAction{Tab=tab,Import=true};
     AddButton((object)input,a.Caption,()=>Receive(a.Tab,null),false,a.Key);
    }
    AddButton((object)input,"Обновить список",RequestRefresh,true,"import.refresh");
    LastError="";
   }catch{ClearControls();throw;}
  }
  internal string RibbonXml(){
   XNamespace ns="http://schemas.microsoft.com/office/2009/07/customui";
   var menu=new XElement(ns+"menu");ribbon.Clear();
   int i=0;
   foreach(bool move in new[]{false,true}){
    var sub=new XElement(ns+"menu",new XAttribute("id",move?"SBMoveGroup":"SBCopyGroup"),new XAttribute("label",TargetAction.Label(move)));
    if(current.Length==0)sub.Add(new XElement(ns+"button",new XAttribute("id","SBEmpty"+(++i)),new XAttribute("label",Wire.Status),new XAttribute("enabled","false")));
    foreach(var tab in current){
     string key="SBTarget"+(++i);
     var a=new TargetAction{Tab=tab,Move=move};ribbon[key]=a;
     sub.Add(new XElement(ns+"button",new XAttribute("id",key),new XAttribute("label",a.Caption),new XAttribute("onAction","SendTarget")));
    }menu.Add(sub);
   }
   var input=new XElement(ns+"menu",new XAttribute("id","SBImportGroup"),new XAttribute("label",FromGoogle));
   foreach(var tab in current.Where(t=>!t.Manual)){
    string key="SBImport"+(++i);
    var a=new TargetAction{Tab=tab,Import=true};ribbon[key]=a;
    input.Add(new XElement(ns+"button",new XAttribute("id",key),new XAttribute("label",a.Caption),new XAttribute("onAction","SendTarget")));
   }
   if(!input.HasElements)input.Add(new XElement(ns+"button",new XAttribute("id","SBImportEmpty"),new XAttribute("label","Откройте таблицу с расширением SheetBridge"),new XAttribute("enabled","false")));
   menu.Add(input);
   menu.Add(new XElement(ns+"button",new XAttribute("id","SBReload"),new XAttribute("label","Обновить список"),new XAttribute("onAction","SendTarget")));
   if(lastExport!=null)menu.Add(new XElement(ns+"button",new XAttribute("id","SBExport"),new XAttribute("label","Показать XLSX для ручного импорта"),new XAttribute("onAction","SendTarget")));
   menu.Add(new XElement(ns+"button",new XAttribute("id","SBMore"),new XAttribute("label","Другие способы переноса…"),new XAttribute("onAction","SendSheet")));
   return menu.ToString(SaveOptions.DisableFormatting);
  }
  internal void RibbonAction(string key){
   if(busy||queued!=null){ShowStatus("Дождитесь окончания переноса.",10);return;}
   if(key=="SBExport"){ShowExport();return;}
   if(key=="SBReload"){RequestRefresh();return;}
   TargetAction a;if(!ribbon.TryGetValue(key,out a)){Problem("Обновите список таблиц.");return;}
   if(!current.Any(t=>TargetAction.Matches(a.Tab,t))&&!a.Tab.Manual){
    var same=current.SingleOrDefault(t=>!t.Manual&&t.tab==a.Tab.tab&&t.book==a.Tab.book&&t.title==a.Tab.title);
    if(same!=null)a=new TargetAction{Tab=same,Move=a.Move,Import=a.Import};
   }
   if(a.Import)Receive(a.Tab,null);else Run(a);
  }
  internal void OpenOptions(){
   if(busy||disposed)return;busy=true;
   try{using(var dialog=new TransferWindow(excel,null))dialog.ShowDialog(new Window((int)((dynamic)excel).Hwnd));}
   catch(Exception ex){MessageBox.Show(ex.Message,"SheetBridge");}finally{busy=false;}
  }
  static bool Confirm(IWin32Window owner,string text){
   return MessageBox.Show(owner,text,"Google Таблицы",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes;
  }
  internal static Packet Capture(object app,object sheet){
   string temp=Path.Combine(Path.GetTempPath(),"SheetBridge-"+Guid.NewGuid().ToString("N")+".xlsx");
   try{
    Exporter.Save(app,sheet,temp,false);
    return Workbook.Load(temp,Workbook.Pages(temp).Single(),true);
   }finally{if(File.Exists(temp))File.Delete(temp);}
  }
  internal static bool CanRemove(bool moving,Reply r){
   return moving&&r!=null&&r.ok&&String.IsNullOrEmpty(r.error)&&!String.IsNullOrWhiteSpace(r.created);
  }
  void ClearHooks(){
   foreach(var sink in hooks)sink.Dispose();
   hooks.Clear();
  }
  void ClearControls(){
   ClearHooks();foreach(dynamic c in top)try{c.Delete(true);}catch{}top.Clear();
  }
  public void Dispose(){
   if(disposed)return;disposed=true;pending=null;timer.Stop();timer.Dispose();ClearStatus();ClearControls();ribbon.Clear();
  }
 }

 // The registered add-in owns its menus. The running app supplies temporary menus
 // when the active Excel instance did not load it.
 internal sealed class LiveExcel:IDisposable {
  readonly Timer timer=new Timer{Interval=3400};
  readonly Action<string> status;
  ExcelMenu menu;object attached;
  internal LiveExcel(Action<string> notify){status=notify;timer.Tick+=Probe;timer.Start();Probe(null,null);}
  internal bool Busy {get{return menu!=null&&menu.Busy;}}
  void Release(){if(menu!=null)menu.Dispose();attached=null;menu=null;}
  void Probe(object sender,EventArgs e){
   if(Busy)return;
   try{
    var instances=Process.GetProcessesByName("EXCEL");foreach(var proc in instances)proc.Dispose();
    if(instances.Length==0){Release();status("Ожидание Excel");return;}
    object app=Marshal.GetActiveObject("Excel.Application");
    if(!Object.ReferenceEquals(attached,app)){Release();attached=app;}
    bool connected=false;
    try{connected=(bool)((dynamic)app).COMAddIns.Item("SheetBridge.Connect").Connect;}catch{}
    if(connected&&ExcelMenu.Present(app,true)){if(menu!=null){menu.Dispose();menu=null;}status("Excel  •  надстройка подключена");return;}
    if(menu==null){
     if(ExcelMenu.Present(app)){status("Excel  •  найдено меню");return;}
     menu=new ExcelMenu(app,false);menu.Start();
    }
    status(menu.Mounted?"Excel  •  меню подключено":"Excel  •  подключение меню");
   }catch(COMException ex){
    if(ex.ErrorCode==unchecked((int)0x80010108)||ex.ErrorCode==unchecked((int)0x800706BA))Release();
    status("Ожидание доступной книги Excel");
   }catch{status("Ожидание Excel");}
  }
  public void Dispose(){timer.Stop();timer.Dispose();Release();}
 }
}
