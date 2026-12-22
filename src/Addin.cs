using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Reflection;
[assembly: ComVisible(false)]
[assembly: AssemblyVersion("4.1.0.0")]
namespace SheetBridge {
 [ComVisible(true),Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IDTExtensibility2 {
  [DispId(1)]void OnConnection([MarshalAs(UnmanagedType.IDispatch)]object app,int mode,[MarshalAs(UnmanagedType.IDispatch)]object addin,[In,Out,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)]ref Array custom);
  [DispId(2)]void OnDisconnection(int mode,[In,Out]ref Array custom);
  [DispId(3)]void OnAddInsUpdate([In,Out]ref Array custom);
  [DispId(4)]void OnStartupComplete([In,Out]ref Array custom);
  [DispId(5)]void OnBeginShutdown([In,Out]ref Array custom);
 }
 [ComVisible(true),Guid("000C0396-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
 public interface IRibbonExtensibility {[DispId(1)]string GetCustomUI([MarshalAs(UnmanagedType.BStr)]string id);}
 [ComVisible(true),Guid("E9D1BF34-56DF-4B60-9B9B-4E2ACB8B9F97"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
 public interface ICommands{
  [DispId(91)]void SendSheet([MarshalAs(UnmanagedType.IDispatch)]object control);
  [DispId(92)][return:MarshalAs(UnmanagedType.BStr)]string Targets([MarshalAs(UnmanagedType.IDispatch)]object control);
  [DispId(93)]void SendTarget([MarshalAs(UnmanagedType.IDispatch)]object control);
 }
 [ComVisible(true),Guid("452FDD1E-2707-4F03-B6D1-B013D9D4723D"),ProgId("SheetBridge.Connect"),ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(ICommands))]
 public class Connect:IDTExtensibility2,IRibbonExtensibility,ICommands {
  ExcelMenu menu;
  public string GetCustomUI(string id){
   return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs><tab idMso='TabHome'><group id='SheetBridgeGroup' label='Google Таблицы'><dynamicMenu id='SBExcelMenu' size='large' label='Перенести листы' imageMso='FileSendAsAttachment' getContent='Targets' invalidateContentOnDrop='true' screentip='Переместить или скопировать в Google Таблицы'/></group></tab></tabs></ribbon></customUI>";
  }
  public void OnConnection(object app,int mode,object addin,ref Array custom){
   if(menu!=null)menu.Dispose();menu=new ExcelMenu(app,true);menu.Start();
  }
  public void OnStartupComplete(ref Array custom){if(menu!=null)menu.RequestRefresh();}
  public void OnDisconnection(int mode,ref Array custom){if(menu!=null)menu.Dispose();menu=null;}
  public void OnAddInsUpdate(ref Array custom){}
  public void OnBeginShutdown(ref Array custom){if(menu!=null)menu.Dispose();menu=null;}
  public string Targets(object control){return menu==null?"<menu xmlns='http://schemas.microsoft.com/office/2009/07/customui'/>":menu.RibbonXml();}
  public void SendTarget(object control){if(menu!=null)menu.RibbonAction((string)((dynamic)control).Id);}
  public void SendSheet(object control){if(menu!=null)menu.OpenOptions();}
 }
 internal class Window:IWin32Window{
  public IntPtr Handle{get;private set;}public Window(int h){Handle=new IntPtr(h);}
 }
 internal static class Exporter{
  internal static void Save(dynamic app,dynamic original,string file,bool values){
   dynamic book=original.Parent,temp=null;
   bool alerts=app.DisplayAlerts,events=app.EnableEvents,screen=app.ScreenUpdating;
   try{
    app.EnableEvents=false;app.DisplayAlerts=false;app.ScreenUpdating=false;
    original.Copy();
    temp=app.ActiveWorkbook;
    if(Object.ReferenceEquals((object)book,(object)temp)){temp=null;throw new Exception("Excel не создал временную книгу.");}
    if(temp.Sheets.Count!=1)throw new Exception("Выберите только один лист.");
    dynamic tab=temp.Worksheets[1];
    if(temp.Connections.Count!=0 || tab.PivotTables().Count!=0)throw new Exception("На листе есть подключение или сводная таблица с кэшем. Для передачи подготовьте отдельный лист со значениями.");
    if(values){
     dynamic area=tab.UsedRange;
     if((double)area.CountLarge>5000000)throw new Exception("Слишком большой используемый диапазон для режима значений.");
     area.Copy();try{area.PasteSpecial(-4163);}finally{app.CutCopyMode=false;}
    }
    foreach(int type in new[]{1,2}){
     Array links=temp.LinkSources(type) as Array;
     if(links!=null)foreach(object link in links)temp.BreakLink(link.ToString(),type);
     if(temp.LinkSources(type) is Array)throw new Exception("Не удалось разорвать внешние ссылки в копии.");
    }
    temp.SaveAs(file,51);
    if(!File.Exists(file))throw new IOException("Не удалось сохранить XLSX.");
   }finally{
    try{if(temp!=null)temp.Close(false);}finally{
     try{book.Activate();original.Activate();}finally{app.DisplayAlerts=alerts;app.EnableEvents=events;app.ScreenUpdating=screen;}
    }
   }
  }
  internal static bool Movable(dynamic original){
   dynamic book=original.Parent;
   if(book.ReadOnly||book.ProtectStructure||book.Path==""||book.MultiUserEditing)return false;
   int count=0;foreach(dynamic s in book.Sheets)if((int)s.Visible==-1)count++;
   return count>1;
  }
  internal static string Backup(dynamic sheet) {
   if(!Movable(sheet))throw new Exception("Перемещение недоступно. Исходный лист сохранён.");
   string path=Path.Combine(Wire.Home,"Backups");Directory.CreateDirectory(path);
   string file=Path.Combine(path,DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N").Substring(0,6)+"-"+Path.GetFileName((string)sheet.Parent.Name));
   sheet.Parent.SaveCopyAs(file);
   if(!File.Exists(file)||new FileInfo(file).Length==0)throw new IOException("Не удалось сделать резервную копию.");
   return file;
  }
 }
 internal sealed class TransferDialog:Form{
  dynamic app,sheet;
  ComboBox mode,targets,pos;
  Button submit,refresh,configure,signout;
  TextBox url;
  CheckBox values,move;
  Label status,note;
  bool running;
  static Color green=Color.FromArgb(8,108,78),ink=Color.FromArgb(28,48,57);
  T Add<T>(T c,int x,int y,int w,int h,string t="") where T:Control{
   c.SetBounds(x,y,w,h);c.Text=t;Controls.Add(c);return c;
  }
  Label L(int x,int y,int w,int h,string t){return Add(new Label{AutoSize=false,UseMnemonic=false},x,y,w,h,t);}
  ComboBox C(int y,int width,params string[] items){
   var c=Add(new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,FlatStyle=FlatStyle.Standard},24,y,width,32);
   c.Items.AddRange(items);if(items.Length>0)c.SelectedIndex=0;return c;
  }
  Button B(int x,int y,int w,string title){
   var b=Add(new Button{FlatStyle=FlatStyle.Flat,BackColor=Color.White,Cursor=Cursors.Hand},x,y,w,34,title);
   b.FlatAppearance.BorderColor=Color.FromArgb(198,213,211);return b;
  }
  bool allowMove;
  internal TransferDialog(object x,object s,bool canMove=true){
   allowMove=canMove;
   app=x;sheet=s;Text="SheetBridge  /  Excel → Google Таблицы";
   AutoScaleMode=AutoScaleMode.Dpi;AutoScaleDimensions=new SizeF(96,96);
   BackColor=Color.White;ForeColor=ink;Font=new Font("Segoe UI",10);ClientSize=new Size(572,570);
   FormBorderStyle=FormBorderStyle.FixedDialog;MaximizeBox=MinimizeBox=false;StartPosition=FormStartPosition.CenterParent;
   L(24,16,520,36,"Перенести лист").Font=new Font(Font.FontFamily,17,FontStyle.Bold);
   L(24,57,520,26,(string)sheet.Parent.Name+"   /   "+(string)sheet.Name).ForeColor=green;
   mode=C(96,304,"Автоматически через Google API","Через импорт XLSX в браузере");
   configure=B(340,92,116,"OAuth JSON");signout=B(462,92,86,"Выйти");
   L(24,145,520,23,"Открытые Google Таблицы");
   targets=C(172,408);refresh=B(442,168,106,"Обновить");
   L(24,211,520,22,"Или вставьте ссылку на таблицу");
   url=Add(new TextBox(),24,237,524,30);
   L(24,277,520,24,"Положение нового листа");
   pos=C(302,524,"В конце книги","После листа, открытого в браузере","В начале книги");
   values=Add(new CheckBox(),24,343,524,28,"Заменить формулы значениями в копии");
   move=Add(new CheckBox(),24,372,524,28,"Переместить с удалением оригинала после проверки");
   note=L(24,408,524,63,"");note.ForeColor=Color.FromArgb(77,98,105);
   status=L(24,480,524,42,"");status.ForeColor=green;
   var help=B(24,523,118,"Инструкция");var cancel=B(258,523,96,"Закрыть");submit=B(364,523,184,"Скопировать");
   submit.BackColor=green;submit.ForeColor=Color.White; submit.FlatAppearance.BorderSize=0;
   help.Click+=(a,b)=>Process.Start(Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location),"Guide.html"));
   cancel.Click+=(a,b)=>Close();CancelButton=cancel;
   configure.Click+=(a,b)=>{try{using(var f=new OpenFileDialog{Filter="Google OAuth (*.json)|*.json"})if(f.ShowDialog(this)==DialogResult.OK){Auth.Set(f.FileName);mode.SelectedIndex=0;UpdateMode();status.Text="Клиент подключён. Вход в Google при первой отправке.";}}catch(Exception e){Error(e.Message);}};
   signout.Click+=(a,b)=>{try{Auth.Forget();status.Text="Локальный ключ входа удалён.";}catch(Exception e){Error(e.Message);}};
   mode.SelectedIndexChanged+=(a,b)=>UpdateMode();move.CheckedChanged+=(a,b)=>UpdateMode();
   refresh.Click+=async(a,b)=>await Reload();Shown+=async(a,b)=>await Reload();
   submit.Click+=async(a,b)=>await Run();
   FormClosing+=(a,b)=>{if(running)b.Cancel=true;};
   mode.SelectedIndex=1;UpdateMode();
  }
  void UpdateMode(){
   bool auto=mode.SelectedIndex==0;pos.Enabled=auto;move.Enabled=allowMove && auto && Exporter.Movable(sheet);if(!move.Enabled)move.Checked=false;
   submit.Text=auto?(move.Checked?"Переместить":"Скопировать"):"Подготовить XLSX";
   note.Text=!auto?"Excel подготовит файл с одним листом. В браузере выберите «Файл → Импортировать → Загрузка → Вставить новые листы».":(!Auth.Ready?"Укажите JSON клиента Google для компьютера. Пошаговая настройка доступна по кнопке «Инструкция».":"Связи с другими листами заменяются значениями. Проверьте скрытые строки и объекты. "+(move.Enabled?"Существующие листы останутся на месте.":"Эту книгу можно только копировать."));
  }
  void Lock(bool on,string text){
   running=on;foreach(Control c in Controls)if(!(c is Label))c.Enabled=!on;
   if(!on)UpdateMode();UseWaitCursor=on;status.Text=text;
  }
  async Task Reload(){
   Lock(true,"Ищу вкладки…");
   try{
    var t=await Task.Run(()=>Wire.Tabs());targets.Items.Clear();targets.Items.AddRange(t);
    if(t.Length>0)targets.SelectedIndex=0;
    Lock(false,t.Length>0?"Найдено вкладок: "+t.Length+". Проверьте выбранный файл.":"Вкладок нет. Вставьте ссылку или подключите расширение браузера.");
   }catch(Exception e){Lock(false,e.Message);}
  }
  void Error(string text){MessageBox.Show(this,text,"SheetBridge",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
  bool Ask(string text){return MessageBox.Show(this,text,"SheetBridge",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes;}
  async Task Run(){
   bool auto=mode.SelectedIndex==0,remove=move.Checked;
   var job=new Job{name=(string)sheet.Name,position=pos.SelectedIndex};
   string dir=null;
   try{
    job.target=String.IsNullOrWhiteSpace(url.Text)?targets.SelectedItem as Tab:Tab.Url(url.Text);
    if(job.target!=null&&job.target.Manual&&auto)throw new Exception("Для API вставьте ссылку на таблицу.");
    if(job.target==null&&auto)throw new Exception("Выберите таблицу или вставьте ссылку.");
    Lock(true,"Подготовка листа…");
    dir=Path.Combine(auto?Path.GetTempPath():Path.Combine(Wire.Home,"Exports"),"SheetBridge-"+Guid.NewGuid().ToString("N"));
    Directory.CreateDirectory(dir);
    string name=String.Concat(job.name.Select(c=>Path.GetInvalidFileNameChars().Contains(c)?'_':c));
    job.file=Path.Combine(dir,"Excel - "+name+".xlsx");
    if(!auto){
     Exporter.Save(app,sheet,job.file,values.Checked);
     Process.Start("explorer.exe","/select,\""+job.file+"\"");
     if(job.target!=null){bool shown=await Task.Run(()=>Wire.Focus(job.target,""));if(!shown)Error("Выбранная вкладка изменилась. Откройте нужную таблицу перед импортом.");}
     MessageBox.Show(this,"Файл выделен в Проводнике. В нужной Google Таблице откройте «Файл → Импортировать → Загрузка». Перетащите туда XLSX и выберите «Вставить новые листы».\n\nНе выбирайте замену таблицы. После импорта удалите локальный XLSX, если он больше не нужен.\n\n"+job.file,"Импорт одного листа");
     return;
    }
    status.Text="Вход в Google и проверка таблицы…";job.stage="Подключение";
    string access=await Task.Run(()=>Auth.Access());
    using(var api=new Google(access)){
     await Task.Run(()=>api.Inspect(job));
     if(!Ask("Добавить лист «"+job.finalName+"» в «"+job.destination+"»?\n\nID таблицы: "+job.target.book+"\n"+pos.Text+"\n\nКопия XLSX пройдёт конвертацию на Google Диске. Проверьте, кому доступна таблица."))return;
     status.Text="Excel создаёт копию листа…";job.stage="Экспорт из Excel";
     Exporter.Save(app,sheet,job.file,values.Checked);
     status.Text="Копирую и проверяю новый лист…";
     await Task.Run(()=>api.Transfer(job));
    }
    if(job.warning!="")Error(job.warning);
    try{await Task.Run(()=>Wire.Focus(job.target,job.newGid));}catch{Error("Откройте добавленный лист вручную.");}
    string result="В таблице «"+job.destination+"» создан лист «"+job.finalName+"».";
    if(remove&&job.verified&&job.warning==""&&Ask(result+"\n\nСверьте данные и формулы в браузере. Удаление исходного листа может нарушить формулы других листов. Перед удалением будет создана локальная резервная копия всей книги.\n\nВы проверили результат и хотите удалить «"+job.name+"» из Excel?")){
     job.stage="Резервная копия книги";string backup=Exporter.Backup(sheet);
     job.stage="Удаление листа в Excel";bool alerts=app.DisplayAlerts;
     dynamic sourceBook=sheet.Parent; int before=sourceBook.Sheets.Count;
     try{app.DisplayAlerts=false;sheet.Delete();}finally{app.DisplayAlerts=alerts;}
     if(sourceBook.Sheets.Count!=before-1)throw new Exception("Проверьте исходную книгу. Excel не подтвердил удаление.");
     result+="\n\nПапка резервной копии:\n"+Path.GetDirectoryName(backup)+"\n\nПроверьте изменения и сохраните книгу Excel.";
    }else result+="\nИсходный лист сохранён.";
    MessageBox.Show(this,result,"Готово");running=false;Close();
   }catch(Exception e){
    Error(job.stage+"  "+e.Message+(job.started?"\n\nЛист мог уже добавиться. Проверьте таблицу перед повторной отправкой.":"")+"\n"+job.warning);
   }finally{
    if(auto&&job.file!=null)try{File.Delete(job.file);Directory.Delete(dir,false);}catch{Error("Проверьте временный файл:\n"+job.file);}
    if(!IsDisposed&&running)Lock(false,job.started?"Проверьте результат в Google Таблицах.":"");
   }
  }
 }
}


