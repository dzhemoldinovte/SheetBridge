using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Diagnostics;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

namespace SheetBridge {
 internal sealed class TransferWindow:Form {
  readonly object host;
  object excel,book;
  string source,path,export;
  long length;
  DateTime stamp;
  bool busy,review,updating;
  CheckedListBox sheets;
  ComboBox targets;
  Label filename,connection,status,counter;
  Button submit,save,show,refresh;
  readonly Color ink=Color.FromArgb(22,51,55),green=Color.FromArgb(0,104,82),muted=Color.FromArgb(69,92,98);
  T Add<T>(T c,int x,int y,int w,int h,string t="") where T:Control{
   c.SetBounds(x,y,w,h);c.Text=t;Controls.Add(c);return c;
  }
  Label L(int x,int y,int w,int h,string t,int size=10,bool bold=false){
   return Add(new Label{AutoSize=false,UseMnemonic=false,Font=new Font("Segoe UI",size,bold?FontStyle.Bold:FontStyle.Regular)},x,y,w,h,t);
  }
  Button B(int x,int y,int w,string t,Action act,int h=36){
   var b=Add(new Button{FlatStyle=FlatStyle.Flat,BackColor=Color.White,Cursor=Cursors.Hand},x,y,w,h,t);
   b.FlatAppearance.BorderColor=Color.FromArgb(189,209,204);
   b.Click+=(a,z)=>{if(!busy)try{act();}catch(Exception e){State(Friendly(e),true);}};
   return b;
  }
  void State(string msg,bool error=false){status.Text=msg;status.ForeColor=error?Color.FromArgb(157,50,20):green;}
  internal static string Friendly(Exception e){
   if(e is InvalidDataException||e is System.Xml.XmlException)return "Книга повреждена, зашифрована или имеет другой формат. Откройте её в Excel и сохраните обычную копию XLSX.";
   if(e is UnauthorizedAccessException)return "Нет доступа к файлу или папке. Проверьте права пользователя и доступ к локальным файлам.";
   if(e is COMException)return "Excel недоступен. Завершите редактирование ячейки, закройте диалоги или выберите сохранённый файл. Код "+e.HResult.ToString("X8")+".";
   if(e is IOException)return "Не удалось прочитать или записать файл. Проверьте свободное место и доступ к книге. "+e.Message;
   return e.Message;
  }
  internal TransferWindow(object app,string initial){
   host=app;Text="SheetBridge 4.6   •   Excel → Google Таблицы";
   AutoScaleMode=AutoScaleMode.Dpi;AutoScaleDimensions=new SizeF(96,96);
   BackColor=Color.White;ForeColor=ink;Font=new Font("Segoe UI",10);ClientSize=new Size(780,548);
   StartPosition=FormStartPosition.CenterScreen;FormBorderStyle=FormBorderStyle.FixedSingle;MaximizeBox=false;
   B(303,18,160,"Автозапуск Edge",()=>{EdgeStart.Show(this);State(EdgeStart.Report());});
   B(475,18,142,"Диагностика",Diagnose);
   L(24,16,272,40,"Копирование листов",17,true);
   B(628,18,128,"Инструкция",()=>Process.Start(Path.Combine(Wire.Home,"Guide.html")));
   L(26,60,728,28,"Выберите листы и открытую таблицу. Исходная книга останется без изменений.").ForeColor=muted;
   L(24,100,320,29,"1   Листы Excel",13,true);
   B(26,141,163,"Активный Excel",Active);
   B(198,141,164,"Открыть файл",Pick);
   filename=L(26,190,338,24,"Можно перетащить XLSX или XLSM");filename.AutoEllipsis=true;
   sheets=Add(new CheckedListBox{CheckOnClick=true,IntegralHeight=false,HorizontalScrollbar=true,BorderStyle=BorderStyle.FixedSingle},26,220,336,145);
   counter=L(26,377,182,28,"");
   B(215,370,147,"Выбрать все",()=>{updating=true;bool check=sheets.CheckedItems.Count<sheets.Items.Count;
     try{for(int i=0;i<sheets.Items.Count;i++)sheets.SetItemChecked(i,check);}finally{updating=false;ReviewDone();}});
   sheets.ItemCheck+=(s,e)=>{if(!updating)BeginInvoke(new Action(ReviewDone));};
   L(393,100,360,29,"2   Google Таблицы",13,true);
   targets=Add(new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,DropDownWidth=490},395,144,361,30);
   targets.SelectedIndexChanged+=(a,b)=>{if(!busy)ReviewDone();};
   connection=L(395,185,360,46,"Ищу открытые таблицы…");connection.ForeColor=green;
   refresh=B(395,236,117,"Обновить",async()=>await Reload());
   B(522,236,234,"Подключить браузер",Connect);
   L(395,289,360,81,"Переносятся оформление и поддерживаемые формулы. Для недоступных ссылок берётся сохранённый результат. Во время импорта оставьте Google Таблицу на экране.").ForeColor=muted;
   B(395,370,159,"Только значения…",()=>{using(var dialog=new Desk(null,null))dialog.ShowDialog(this);});
   show=B(565,370,191,"Показать XLSX",()=>Process.Start("explorer.exe","/select,\""+export+"\""));show.Visible=false;
   status=L(26,416,730,60,"");status.AutoEllipsis=true;
   save=B(26,486,205,"Подготовить XLSX",async()=>await Run(true),44);
   submit=B(395,486,361,"Скопировать в Google Таблицы",async()=>await Run(false),44);
   submit.BackColor=green;submit.ForeColor=Color.White;submit.Font=new Font(Font,FontStyle.Bold);submit.FlatAppearance.BorderSize=0;
   AllowDrop=true;
   DragEnter+=(a,e)=>{if(!busy&&e.Data.GetDataPresent(DataFormats.FileDrop))e.Effect=DragDropEffects.Copy;};
   DragDrop+=(a,e)=>{if(busy)return;var files=e.Data.GetData(DataFormats.FileDrop) as string[];
    if(files!=null&&files.Length==1)Open(files[0]);else State("Перетащите одну книгу.",true);};
   FormClosing+=(a,b)=>{if(busy)b.Cancel=true;};
   Shown+=async(a,b)=>{
#if TEST
    if(initial=="::test::")return;
#endif
    if(initial!=null)Open(initial);else Active();
    await Reload();
    var retry=new Timer{Interval=5000};
    bool scanning=false;
    retry.Tick+=async(x,y)=>{
     if(busy||scanning||review||targets.Items.Count>0||!Visible||!Enabled)return;
     scanning=true;
     try{
      var found=await Task.Run(()=>TargetAction.Unique(Wire.Tabs().Where(t=>!t.Manual).ToArray()));
      if(IsDisposed||busy||review||targets.Items.Count>0||found.Length==0)return;
      targets.Items.AddRange(found);
      if(found.Length==1)targets.SelectedIndex=0;
      connection.Text="Связь установлена. Выберите таблицу и проверьте её название.";
      UpdateButtons();
     }catch{}finally{scanning=false;}
    };
    FormClosed+=(x,y)=>retry.Dispose();
    retry.Start();
   };
   UpdateButtons();
  }
  void Diagnose(){
   var lines=new System.Text.StringBuilder();
   lines.AppendLine("SheetBridge 4.6    •    Windows "+(Environment.Is64BitOperatingSystem?"64":"32")+" бит");
   foreach(var view in new[]{Microsoft.Win32.RegistryView.Registry32,Microsoft.Win32.RegistryView.Registry64}){
    if(view==Microsoft.Win32.RegistryView.Registry64&&!Environment.Is64BitOperatingSystem)continue;
    using(var hive=Microsoft.Win32.RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.CurrentUser,view)){
     using(var k=hive.OpenSubKey(@"Software\Classes\CLSID\{452FDD1E-2707-4F03-B6D1-B013D9D4723D}\InprocServer32"))
     using(var a=hive.OpenSubKey(@"Software\Microsoft\Office\Excel\Addins\SheetBridge.Connect")){
      Uri uri;
      bool ok=k!=null&&Uri.TryCreate(k.GetValue("CodeBase") as string,UriKind.Absolute,out uri)&&uri.IsFile&&File.Exists(uri.LocalPath)&&Convert.ToString(k.GetValue("Assembly")).Contains("Version=4.6.");
      lines.AppendLine("Регистрация Excel "+(view==Microsoft.Win32.RegistryView.Registry32?"32":"64")+" бит — "+(!ok?"повторите установку":a==null||!Object.Equals(a.GetValue("LoadBehavior"),3)?"автозагрузка не включена":"настроена"));
     }
    }
   }
   try{
    dynamic x=host??Marshal.GetActiveObject("Excel.Application");
    lines.AppendLine("Excel "+x.Version+" — "+((bool)x.COMAddIns.Item("SheetBridge.Connect").Connect?"надстройка загружена":"надстройка не загружена"));
    lines.AppendLine(ExcelMenu.Present((object)x)?"Меню листов найдено.":"Меню листов не найдено.");
   }catch{lines.AppendLine("Нет доступа к запущенной копии Excel.");}
   var json=Path.Combine(Wire.Home,"host.json");
   bool installed=false;
   try{var data=Wire.Read<System.Collections.Generic.Dictionary<string,object>>(File.ReadAllText(json));installed=File.Exists((string)data["path"]);}catch{}
   lines.AppendLine("Модуль браузера — "+(installed?"файл найден":"повторите установку"));
   lines.AppendLine(EdgeStart.Report());
   lines.AppendLine("Последняя проверка — "+connection.Text);
   lines.AppendLine("\nЕсли Excel не подключён, нажмите «Открыть файл». Если браузер не подключён, выберите «Подключить браузер» или «Подготовить XLSX».");
   MessageBox.Show(this,lines.ToString(),"Проверка подключения",MessageBoxButtons.OK,MessageBoxIcon.Information);
  }
  void Connect(){
   string folder=Path.Combine(Wire.Home,"Browser");
   if(!File.Exists(Path.Combine(folder,"manifest.json")))throw new Exception("Файлы расширения отсутствуют. Повторите установку SheetBridge.");
   try{Clipboard.SetText(folder);}catch{Process.Start(Path.Combine(Wire.Home,"Guide.html"));throw new Exception("Буфер обмена занят. Выберите папку %LOCALAPPDATA%\\SheetBridge\\Browser.");}
   State("Путь к папке скопирован. В Edge откройте edge://extensions → Режим разработчика → Загрузить распакованное. Вставьте путь через Ctrl+V. Затем откройте таблицу и нажмите «Обновить».");
   Process.Start(Path.Combine(Wire.Home,"Guide.html"));
  }
  void ReviewDone(){review=false;UpdateButtons();}
  void UpdateButtons(){
   int n=sheets.CheckedItems.Count;
   counter.Text="Выбрано "+n+" из "+sheets.Items.Count;
   save.Enabled=!busy&&n>0;
   submit.Enabled=save.Enabled&&targets.SelectedItem!=null&&!review;
   submit.BackColor=submit.Enabled?green:Color.FromArgb(224,233,231);
   show.Visible=export!=null&&File.Exists(export);
   refresh.Text=review?"Проверил":"Обновить";
  }
  void Lock(bool on){
   busy=on;
   foreach(Control c in Controls)if(!(c is Label))c.Enabled=!on;
   UseWaitCursor=on;UpdateButtons();
  }
  async Task Reload(){
   var old=targets.SelectedItem as Tab;
   Lock(true);connection.Text="Проверяю подключение…";
   try{
    var all=await Task.Run(()=>TargetAction.Unique(Wire.Tabs().Where(t=>!t.Manual).ToArray()));
    targets.Items.Clear();targets.Items.AddRange(all);
    targets.SelectedIndex=old==null?(all.Length>0?0:-1):Array.FindIndex(all,t=>TargetAction.Matches(old,t));
    connection.Text=all.Length==0?Wire.Status+". Откройте таблицу и нажмите «Обновить».":targets.SelectedIndex<0?"Предыдущая вкладка закрыта. Выберите получателя.":"Подключено. Найдено таблиц — "+all.Length+". Проверьте название и конец адреса.";
    if(review)State("Перед повтором убедитесь, что листы ещё не добавлены.");
    review=false;
   }catch(Exception e){targets.Items.Clear();connection.Text=Friendly(e);}
   finally{Lock(false);}
  }
  void ResetSource(){
   excel=book=null;path=source=null;filename.Text="Выберите XLSX или XLSM";
   sheets.Items.Clear();ReviewDone();
  }
  void Fill(string title,string[] names,string[] selected){
   updating=true;
   try{filename.Text=title;foreach(var n in names)sheets.Items.Add(n,selected.Contains(n));}
   finally{updating=false;ReviewDone();}
   State(path==null?"Выбрана открытая книга. После смены книги нажмите «Активный Excel».":"Будет использована сохранённая версия файла. Если данные менялись, пересчитайте и сохраните книгу.");
  }
  void Active(){
   ResetSource();
   try{
    excel=host??Marshal.GetActiveObject("Excel.Application");
    book=((dynamic)excel).ActiveWorkbook;
    if(book==null)throw new Exception("Откройте книгу в Excel или выберите файл.");
    dynamic wb=book;
    var list=new System.Collections.Generic.List<string>();
    foreach(dynamic sh in wb.Worksheets)if((int)sh.Visible==-1&&(int)sh.Type==-4167)list.Add((string)sh.Name);
    source=(string)wb.FullName;
    Fill((string)wb.Name,list.ToArray(),ExcelMenu.Group(excel));
   }catch(Exception e){ResetSource();State(e is COMException?"Откройте книгу в Excel или нажмите «Открыть файл». Для работы с файлом надстройка не требуется.":Friendly(e),true);}
  }
  void Pick(){
   using(var f=new OpenFileDialog{Filter="Книги Excel (*.xlsx, *.xlsm)|*.xlsx;*.xlsm",CheckFileExists=true})
    if(f.ShowDialog(this)==DialogResult.OK)Open(f.FileName);
  }
  internal void Open(string file){
   ResetSource();
   try{
    var info=new FileInfo(file);
    if(!new[]{".xlsx",".xlsm"}.Contains(info.Extension.ToLowerInvariant())||info.Name.StartsWith("~$"))
     throw new Exception("Выберите обычную книгу XLSX или XLSM. Для XLS и XLSB сохраните копию в формате XLSX.");
    stamp=info.LastWriteTimeUtc;length=info.Length;
    var names=Workbook.Pages(file).Select(p=>p.name).ToArray();
    path=file;Fill(info.Name,names,names.Take(1).ToArray());
   }catch(Exception e){ResetSource();State(Friendly(e),true);}
  }
  internal static string CopyFile(string file,DateTime modified,long size){
   var temp=Path.Combine(Path.GetTempPath(),"SheetBridge-"+Guid.NewGuid().ToString("N")+".xlsx");
   try{
    using(var input=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete)){
     if(input.Length!=size||File.GetLastWriteTimeUtc(file)!=modified)throw new Exception("Книга изменилась. Выберите файл заново.");
     using(var output=new FileStream(temp,FileMode.CreateNew,FileAccess.Write))input.CopyTo(output);
     if(input.Length!=size||File.GetLastWriteTimeUtc(file)!=modified)throw new Exception("Книга изменилась при чтении. Выберите файл заново.");
    }
    return temp;
   }catch{try{File.Delete(temp);}catch{}throw;}
  }
  async Task Run(bool local){
   if(busy)return;
   var names=sheets.CheckedItems.Cast<string>().ToArray();
   var t=local?new Tab{window=1}:targets.SelectedItem as Tab;
   if(names.Length==0||t==null||review&&!local)return;
   Lock(true);State("Готовлю копию книги…");export=null;show.Visible=false;
   string tmp=null;Batch batch=null;
   using(var clock=new Timer{Interval=300}){
    try{
     if(path!=null)tmp=await Task.Run(()=>CopyFile(path,stamp,length));
     else{
      if(book==null||!Object.ReferenceEquals(book,(object)((dynamic)excel).ActiveWorkbook)||(string)((dynamic)book).FullName!=source)
       throw new Exception("Активная книга изменилась. Нажмите «Активный Excel» и выберите листы заново.");
      if((int)((dynamic)excel).CalculationState!=0)throw new Exception("Дождитесь окончания расчёта Excel. При ручном расчёте нажмите F9.");
      tmp=ExcelMenu.Snapshot(book);
     }
     batch=new Batch(tmp,names,t);
     clock.Tick+=(a,b)=>State(batch.progress);clock.Start();
     await Task.Run(()=>batch.Send());clock.Stop();
     review=!local;
     if(batch.verified)State("Google подтвердил появление вкладок. "+batch.Info().Replace("\n"," ")+" Перед повтором нажмите «Проверил».",batch.stats.Any(s=>s.sourceErrors>0));
     else{
      export=batch.largeFile;
      State((local?"XLSX готов. ":batch.reason+" Сначала проверьте вкладки. " )+"Если их нет, нажмите «Показать XLSX» и в Google выберите «Файл → Импортировать → Загрузка → Вставить новые листы».",!local);
     }
    }catch(Exception e){clock.Stop();State(Friendly(e),true);}
    finally{
     if(tmp!=null)try{File.Delete(tmp);}catch{State("Проверьте результат. Не удалось удалить временную копию — "+tmp,true);}
     Lock(false);
    }
   }
  }
 }
}
