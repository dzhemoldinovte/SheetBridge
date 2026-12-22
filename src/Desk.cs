using System;
using System.IO;
using System.Linq;
using System.Drawing;
using System.Windows.Forms;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Reflection;
namespace SheetBridge {
 internal static class Desktop {
  [STAThread] public static void Main(string[] args){
   Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);
   using(var main=new Desk(null,null,args.Length>0?args[0]:null)){
    using(var live=new LiveExcel(s=>main.Text="SheetBridge 4   •   "+s)){
     main.FormClosing+=(a,b)=>{if(live.Busy)b.Cancel=true;};
     Application.Run(main);
    }
   }
  }
 }
 internal sealed class Desk:Form {
  dynamic excel,sheet;
  readonly bool inside;
  readonly string initial;
  string file;
  Packet packet;
  Label status,summary,source,connection,warning,head;
  ComboBox sheets,targets;
  CheckBox move,styled;
  Button submit,choose,use,legacy,copy;
  DataGridView preview;
  bool busy,changing;
  Color green=Color.FromArgb(0,111,85),ink=Color.FromArgb(18,47,51),muted=Color.FromArgb(76,101,108),border=Color.FromArgb(207,222,221);
  T Add<T>(T c,int x,int y,int w,int h,string t="") where T:Control{
   c.SetBounds(x,y,w,h);c.Text=t;Controls.Add(c);return c;
  }
  Label L(int x,int y,int w,int h,string t,float size=10,bool bold=false){
   return Add(new Label{AutoSize=false,UseMnemonic=false,AutoEllipsis=true,Font=new Font("Segoe UI",size,bold?FontStyle.Bold:FontStyle.Regular),BackColor=Color.Transparent},x,y,w,h,t);
  }
  ComboBox C(int x,int y,int w){return Add(new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,FlatStyle=FlatStyle.Standard,DropDownWidth=Math.Max(500,w)},x,y,w,30);}
  Button B(int x,int y,int w,string title,int height=34){
   var b=Add(new Button{FlatStyle=FlatStyle.Flat,BackColor=Color.White,Cursor=Cursors.Hand,UseVisualStyleBackColor=false},x,y,w,height,title);
   b.FlatAppearance.BorderColor=border;return b;
  }
  internal Desk(object x,object s,string start=null){
   excel=x;sheet=s;inside=s!=null;initial=start;Text="SheetBridge 4   •   Excel → Google Таблицы";
   AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;BackColor=Color.White;ForeColor=ink;
   Font=new Font("Segoe UI",10);ClientSize=new Size(734,625);FormBorderStyle=FormBorderStyle.FixedSingle;
   StartPosition=inside?FormStartPosition.CenterParent:FormStartPosition.CenterScreen;
   MaximizeBox=false;MinimizeBox=!inside;AllowDrop=!inside;
   try{Icon=Icon.ExtractAssociatedIcon(Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location),"SheetBridgeApp.exe"));}catch{}
   head=L(24,16,480,37,"Перенести лист",19,true);
   var help=B(569,19,140,"Как подключить");
   help.Click+=(a,b)=>{try{Process.Start(Path.Combine(Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location),"Guide.html"));}catch(Exception e){MessageBox.Show(e.Message);}};
   L(26,60,650,24,"В Excel нажмите правой кнопкой на ярлык листа и выберите таблицу в меню.",10).ForeColor=muted;
   L(25,99,350,27,"1    Откуда",12,true).ForeColor=green;
   L(384,99,310,27,"2    Куда",12,true).ForeColor=green;
   choose=B(25,134,144,"Открыть файл");
   use=B(178,134,171,"Активный Excel");
   connection=L(383,138,209,30,"Ищу вкладки…",9);connection.ForeColor=muted;
   var refresh=B(597,134,112,"Обновить");
   source=L(25,177,330,24,"Или перетащите XLSX / XLSM в окно",9);source.ForeColor=muted;
   L(383,177,335,24,"Яндекс Браузер  ·  Chrome  ·  Edge",9).ForeColor=muted;
   sheets=C(25,202,324);targets=C(383,202,326);
   summary=L(25,248,685,24,"Предпросмотр",10,true);
   preview=Add(new DataGridView{AllowUserToResizeRows=false,AllowUserToResizeColumns=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,ReadOnly=true,RowHeadersVisible=false,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,EnableHeadersVisualStyles=false,BorderStyle=BorderStyle.None,BackgroundColor=Color.FromArgb(244,248,247),GridColor=border,CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal,ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing,ColumnHeadersHeight=26,ScrollBars=ScrollBars.None,TabStop=false},25,276,684,130);
   preview.DefaultCellStyle.Font=new Font("Segoe UI",9);preview.DefaultCellStyle.SelectionBackColor=Color.FromArgb(223,243,235);preview.DefaultCellStyle.SelectionForeColor=ink;preview.RowTemplate.Height=25;
   preview.ColumnHeadersDefaultCellStyle.BackColor=Color.FromArgb(230,241,237);preview.ColumnHeadersDefaultCellStyle.ForeColor=green;
   styled=Add(new CheckBox{Checked=true},25,413,306,30,"Сохранить базовое оформление");
   move=Add(new CheckBox(),339,413,380,30,"После проверки предложить удаление в Excel");
   warning=L(25,445,684,46,"Передаются значения. Оригинал остаётся в книге. Для переноса формул откройте лист в Excel и выберите «Импорт XLSX».",9);warning.ForeColor=muted;
   status=L(25,497,684,50,"Откройте файл или выберите активный лист Excel.",10,true);status.ForeColor=green;
   legacy=B(25,558,147,"Импорт XLSX",43);copy=B(182,558,184,"В буфер обмена",43);
   submit=B(383,558,326,"Перенести в Google Таблицы",43);submit.ForeColor=Color.White;submit.Font=new Font(Font,FontStyle.Bold);submit.BackColor=green;submit.FlatAppearance.BorderSize=0;
   submit.FlatAppearance.MouseOverBackColor=Color.FromArgb(0,91,70);submit.FlatAppearance.MouseDownBackColor=ink;
   var tip=new ToolTip{AutoPopDelay=10000,InitialDelay=300};
   tip.SetToolTip(legacy,"Для открытого листа Excel. Экспорт одного листа в XLSX и дополнительные способы переноса.");
   tip.SetToolTip(move,"Для перемещения нажмите правой кнопкой на ярлык исходного листа в Excel.");
   tip.SetToolTip(copy,"Скопировать значения для ручной вставки на новом листе через Ctrl+V.");
   Shown+=async(a,b)=>{
#if TEST
    if(initial=="::test::")return;
#endif
    await RefreshTabs();if(inside)await FromExcel();else if(!String.IsNullOrEmpty(initial))await LoadFile(initial);};
   choose.Click+=async(a,b)=>{using(var f=new OpenFileDialog{Filter="Книги Excel (*.xlsx, *.xlsm)|*.xlsx;*.xlsm",CheckFileExists=true})if(f.ShowDialog(this)==DialogResult.OK)await LoadFile(f.FileName);};
   DragEnter+=(a,b)=>{if(!busy&&b.Data.GetDataPresent(DataFormats.FileDrop))b.Effect=DragDropEffects.Copy;};
   DragDrop+=async(a,b)=>{if(!busy){var files=b.Data.GetData(DataFormats.FileDrop) as string[];if(files!=null&&files.Length>0)await LoadFile(files[0]);}};
   sheets.SelectedIndexChanged+=async(a,b)=>{if(!changing&&!busy&&!String.IsNullOrEmpty(file))await Reload();};
   styled.CheckedChanged+=async(a,b)=>{if(!busy&&packet!=null){if(file!=null)await Reload();else await FromExcel();}};
   use.Click+=async(a,b)=>await FromExcel();refresh.Click+=async(a,b)=>await RefreshTabs();
   copy.Click+=(a,b)=>{try{packet.Copy();State("Скопировано. Добавьте новый лист, выберите A1 и нажмите Ctrl+V.");}catch(Exception e){State(e.Message,true);}};
   submit.Click+=async(a,b)=>await Send();
   legacy.Click+=(a,b)=>{try{using(var form=new TransferDialog((object)excel,(object)sheet,inside))form.ShowDialog(this);if(inside)Close();else{Clear();SetBusy(false);State("Выберите лист для следующего переноса.");}}catch(Exception e){State(e.Message,true);}};
   FormClosing+=(a,b)=>{if(busy)b.Cancel=true;};SetBusy(false);
  }
  void State(string msg,bool error=false){status.Text=msg;status.ForeColor=error?Color.FromArgb(155,69,20):green;}
  void SetBusy(bool on){
   busy=on;UseWaitCursor=on;
   foreach(Control c in Controls)if(c is Button||c is CheckBox||c is ComboBox)c.Enabled=!on;
   if(on)return;
   choose.Enabled=!inside;use.Text=inside?"Обновить лист":"Активный Excel";
   submit.Enabled=packet!=null&&targets.SelectedIndex>=0;copy.Enabled=packet!=null;
   sheets.Enabled=sheets.Items.Count>1;legacy.Enabled=sheet!=null;
   move.Enabled=false;
   if(inside&&sheet!=null&&packet!=null)try{move.Enabled=Exporter.Movable(sheet);}catch{}
   if(!move.Enabled)move.Checked=false;
  }
  void Clear(){
   changing=true;packet=null;file=null;if(!inside){sheet=null;excel=null;}sheets.Items.Clear();source.Text="Откройте книгу Excel";summary.Text="Предпросмотр";preview.Columns.Clear();changing=false;
  }
  async Task RefreshTabs(){
   SetBusy(true);connection.Text="Поиск таблиц…";var prev=targets.SelectedItem as Tab;
   try{
    var t=await Task.Run(()=>Wire.Tabs());targets.Items.Clear();targets.Items.AddRange(t);
    if(t.Length>0)targets.SelectedIndex=Math.Max(0,Array.FindIndex(t,z=>prev!=null&&z.book==prev.book&&z.tab==prev.tab));
    connection.Text=t.Length>0?"Найдено таблиц  ·  "+t.Length:"Нет доступных таблиц";
    if(t.Length==0)State(Wire.Status+". В Яндекс Браузере проверьте SheetBridge в browser://extensions и откройте нужную вкладку.",true);
    else if(t.All(a=>a.Manual))State(Wire.Status+". Таблица видна по заголовку окна. Доступна ручная вставка в A1 через Ctrl+V.",true);
    else State(packet==null?"Выберите файл Excel или перетащите его в это окно.":"Проверьте выбранную вкладку и нажмите «Перенести».");
   }catch(Exception e){State(e.Message,true);}finally{SetBusy(false);}
  }
  async Task LoadFile(string path){
   SetBusy(true);Clear();State("Читаю книгу…");
   try{
    if(!new[]{".xlsx",".xlsm"}.Contains(Path.GetExtension(path).ToLowerInvariant()))throw new Exception("Выберите XLSX или XLSM.");
    var pages=await Task.Run(()=>Workbook.Pages(path));
    source.Text=Path.GetFileName(path);file=path;changing=true;sheets.Items.AddRange(pages);sheets.SelectedIndex=0;changing=false;
    await Reload();
   }catch(Exception e){State(e.Message,true);}finally{changing=false;SetBusy(false);}
  }
  async Task Reload(){
   SetBusy(true);packet=null;preview.Columns.Clear();summary.Text="Предпросмотр";State("Готовлю значения листа…");
   try{var p=(Page)sheets.SelectedItem;bool format=styled.Checked;string path=file;
    var current=await Task.Run(()=>Workbook.Load(path,p,format));ShowData(current);
   }catch(Exception e){State(e.Message,true);}finally{SetBusy(false);}
  }
  async Task FromExcel(){
   SetBusy(true);Clear();State("Читаю активный лист Excel…");
   string temp=Path.Combine(Path.GetTempPath(),"SheetBridge-"+Guid.NewGuid().ToString("N")+".xlsx");
   try{
    if(!inside){excel=Marshal.GetActiveObject("Excel.Application");if(excel.ActiveWorkbook==null||excel.ActiveSheet==null)throw new Exception("Откройте книгу в Excel.");sheet=excel.ActiveSheet;}
    if(excel.ActiveWindow.SelectedSheets.Count!=1||(int)sheet.Type!=-4167){if(!inside)sheet=null;throw new Exception("Выберите один обычный лист Excel.");}
    source.Text=(string)sheet.Parent.Name;changing=true;sheets.Items.Add((string)sheet.Name);sheets.SelectedIndex=0;changing=false;
    Exporter.Save(excel,sheet,temp,false);
    bool format=styled.Checked;
    var current=await Task.Run(()=>Workbook.Load(temp,Workbook.Pages(temp).Single(),format));ShowData(current);
   }catch(COMException e){State("Excel недоступен. Выберите сохранённый XLSX через «Открыть файл». "+e.Message,true);}
    catch(Exception e){State(e.Message,true);}
    finally{changing=false;try{File.Delete(temp);}catch{MessageBox.Show("Не удалось удалить локальную копию "+temp);}SetBusy(false);}
  }
#if TEST
  internal void ShowTest(Packet p){
   changing=true;source.Text="Пример.xlsx";sheets.Items.AddRange(new[]{"Продажи","Сводка"});sheets.SelectedIndex=0;
   targets.Items.Add(new Tab{active=true,book="exampleK28kXP4",title="Анализ рынка  ·  Ростов-на-Дону"});targets.SelectedIndex=0;
   connection.Text="Вкладок найдено  ·  1";changing=false;ShowData(p);SetBusy(false);
  }
#endif
  internal void ShowData(Packet p){
   packet=p;summary.Text="A1:"+Workbook.Column(p.cols)+p.rows+"     •     "+p.nonEmpty.ToString("N0")+" заполненных ячеек     •     "+p.formulas.ToString("N0")+" формул";
   preview.Columns.Clear();int w=Math.Min(p.cols,5),h=Math.Min(p.rows,4);
   for(int c=1;c<=w;c++){preview.Columns.Add("C"+c,Workbook.Column(c));preview.Columns[c-1].SortMode=DataGridViewColumnSortMode.NotSortable;}
   for(int r=0;r<h;r++){var a=new object[w];for(int c=0;c<w;c++)a[c]=p.sample[r,c];preview.Rows.Add(a);}
   preview.ClearSelection();
   warning.Text=(p.hidden?"Включены скрытые строки или столбцы. ":"")+"Передаются значения, включая результаты формул. Для самих формул используйте «Импорт XLSX» из Excel.";
   State(targets.SelectedIndex<0?"Подключите расширение или скопируйте данные в буфер.":"Лист готов. Проверьте название выбранной Google Таблицы.");
  }
  static bool Confirm(IWin32Window owner,string text){return MessageBox.Show(owner,text,"SheetBridge",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes;}
  internal static string Outcome(Reply reply){
   if(reply.ok)return "Вставка отправлена на лист «"+reply.created+"». Проверьте данные и сохранение в браузере.";
   switch(reply.error){
    case "window":case "windowLost":return "Таблица распознана по окну. Добавьте в ней новый лист и вставьте данные в A1 через Ctrl+V. Оригинал сохранён.";
    case "sleep":return "Вкладка выгружена браузером. Дождитесь её загрузки и повторите перенос.";
    case "changed":case "closed":return "Вкладка закрыта или изменилась. Проверьте таблицу и обновите список в Excel.";
    case "access":return "Не вижу доступной кнопки «Добавить лист». Проверьте права редактора и интерфейс таблицы.";
    case "layout":return "Закройте диалоги в Google Таблицах. Проверьте доступ на редактирование и обновите список вкладок.";
    case "focus":return "Откройте нужную вкладку браузера и повторите. Данные в буфере обмена.";
    case "clipboard":return "Буфер изменился. Проверьте новый лист и скопируйте данные снова перед вставкой.";
    case "manual":return "Проверьте лист «"+reply.created+"». Если он пуст, выберите A1 и нажмите Ctrl+V.";
    default:return "Проверьте вкладку перед повтором. Если данных нет, вставьте их на пустой лист в A1 через Ctrl+V.";
   }
  }
  async Task Send(){
   var t=targets.SelectedItem as Tab;if(t==null||packet==null)return;
   string title=sheets.SelectedItem.ToString();var p=packet;
   bool remove=move.Enabled&&move.Checked;
   if(t.Manual){
    try{if(!Confirm(this,"Скопировать значения для ручной вставки в «"+t.title+"»? Расширение браузера не подтвердило вкладку. Оригинал останется в Excel."))return;
     p.Copy();State(Outcome(Wire.Paste(t,p.marker,title)));}catch(Exception e){State(e.Message,true);}return;
   }
   if(!Confirm(this,"Добавить новый лист из «"+title+"» в документ «"+t.title+"»?\n\nID: "+t.book+"\nДиапазон: A1:"+Workbook.Column(p.cols)+p.rows+"\n\n"+(p.hidden?"Включены скрытые строки или столбцы. ":"")+"Будут переданы значения. Буфер обмена Windows будет заменён."))return;
   SetBusy(true);State("Переключаюсь в браузер и проверяю новую вкладку…");
   try{
    p.Copy();var reply=await Task.Run(()=>Wire.Paste(t,p.marker,title));
    State(Outcome(reply),!reply.ok);
    if(remove&&reply.ok&&inside){
     if(!Confirm(this,"Сначала откройте «"+t.title+"» и сверьте лист «"+reply.created+"», включая все строки и итоги. Дождитесь сохранения в Google.\n\nПриложение не может проверить данные на сервере. Формулы, объекты и часть оформления не копируются. Удаление может нарушить связи в книге.\n\nВы проверили результат и хотите удалить оригинал «"+title+"» в Excel с резервной копией книги?"))return;
     if((string)sheet.Name!=title||!Exporter.Movable(sheet))throw new Exception("Книга изменилась. Удаление отменено.");
     string backup=Exporter.Backup(sheet);
     int old=sheet.Parent.Sheets.Count;dynamic book=sheet.Parent;bool alerts=excel.DisplayAlerts;
     try{excel.DisplayAlerts=false;sheet.Delete();}finally{excel.DisplayAlerts=alerts;}
     if(book.Sheets.Count!=old-1)throw new Exception("Проверьте книгу. Удаление не подтверждено.");
     MessageBox.Show(this,"Резервная копия книги:\n"+backup+"\n\nПроверьте и сохраните книгу в Excel.","Готово");busy=false;Close();return;
    }
   }catch(Exception e){State(e.Message,true);}finally{if(!IsDisposed&&busy)SetBusy(false);}
  }
 }
}

