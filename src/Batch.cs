using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Threading;
using System.Diagnostics;
using System.Collections.Generic;
using System.Threading.Tasks;
namespace SheetBridge {
 internal sealed class Batch {
  internal string file,largeFile,summary="";
  internal Tab target;
  internal Page[] pages;
  internal Formulas[] stats;
  internal bool large;
  internal string reason="";
  readonly string marker=Guid.NewGuid().ToString("N");
  Dictionary<string,string> map;
  byte[] digest;
  internal Batch(string path,string[] order,Tab tab){
   file=path;target=tab;
   var all=Workbook.Pages(path);
   pages=order.Select(n=>all.Single(p=>p.name==n)).ToArray();
   if(pages.Length==0)throw new Exception("Выберите листы.");
  }
  internal string Info(){
   return "Листов: "+pages.Length+"   •   Формул: "+stats.Sum(s=>s.live)+"   •   Из них межлистовых: "+stats.Sum(s=>s.linked)+"\nЗаменено значениями: "+stats.Sum(s=>s.fixedCount)+". Ошибки в исходных данных: "+stats.Sum(s=>s.sourceErrors)+".";
  }
  static byte[] Digest(string path){
   using(var zip=Workbook.Open(path))using(var sha=System.Security.Cryptography.SHA256.Create()){
    using(var buffer=new MemoryStream()){
     foreach(var part in zip.Entries.OrderBy(x=>x.FullName))using(var s=part.Open()){
      var bytes=sha.ComputeHash(s);buffer.Write(bytes,0,bytes.Length);
     }
     return sha.ComputeHash(buffer.ToArray());
    }
   }
  }
  Reply Stage(string op,string payload="",string details=""){
   return Wire.Stage(target,op,details,marker,payload);
  }
  void Manual(string detail){large=true;reason=detail;}
  // Only actual source worksheets are eligible for rebinding. A selected sheet
  // always wins over a same-named tab already present in the destination.
  internal static Dictionary<string,string> BuildMap(Page[] selected,Page[] source,string[] existing){
     var map=Pack.Map(selected);
     var taken=new HashSet<string>(existing,StringComparer.OrdinalIgnoreCase);
     foreach(var p in selected){
      string title=p.name.Trim();if(title.Length==0)title="Лист";
      for(int k=2;taken.Contains(title);k++){
       var suffix=" ("+k+")";int len=Math.Min(31-suffix.Length,p.name.Length);
       if(Char.IsHighSurrogate(p.name[len-1]))len--;
       title=p.name.Substring(0,len).Trim()+suffix;
      }
      taken.Add(title);map[p.name]=title;
     }
     var matches=existing.Where(n=>!String.IsNullOrEmpty(n)).ToLookup(n=>n,StringComparer.OrdinalIgnoreCase);
     foreach(var p in source){
      if(map.ContainsKey(p.name))continue;
      var hits=matches[p.name].Distinct(StringComparer.Ordinal).ToArray();
      if(hits.Length==1)map.Add(p.name,hits[0]);
      else if(hits.Contains(p.name,StringComparer.Ordinal))map.Add(p.name,p.name);
     }
     return map;
  }
  internal void Send(){
   map=Pack.Map(pages);
   if(target.Manual)Manual("Нет прямой связи с расширением.");
   else{
    var plan=Stage("plan");
    if(plan.ok&&plan.names!=null){
     map=BuildMap(pages,Workbook.Pages(file),plan.names);
    }else Manual("Не удалось проверить листы назначения. "+plan.error);
   }
   var dir=Path.Combine(Wire.Home,"Exports");Directory.CreateDirectory(dir);
   largeFile=Path.Combine(dir,"SheetBridge-"+marker.Substring(0,12)+".xlsx");
   try{stats=Pack.Create(file,pages,largeFile,map);digest=Digest(largeFile);}
   catch{if(File.Exists(largeFile))File.Delete(largeFile);throw;}
   foreach(var p in pages)summary+=p.name+"   →   "+map[p.name]+"\n";
   var selectedNames=new HashSet<string>(pages.Select(p=>map[p.name]),StringComparer.OrdinalIgnoreCase);
   var reused=stats.SelectMany(s=>s.references).Where(n=>!selectedNames.Contains(n)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
   if(reused.Length>0)summary+="\nЛисты Google в формулах: "+String.Join(", ",reused.Take(8))+(reused.Length>8?"…":"")+"\n";
   if(large)return;
   if(new FileInfo(largeFile).Length>48*1024*1024){Manual("Для этого размера используйте импорт вручную.");return;}
   int sequence=0;
   using(var s=File.OpenRead(largeFile)){
    var buf=new byte[384*1024];int count;
    while((count=s.Read(buf,0,buf.Length))>0){
     if(!Stage("chunk",Convert.ToBase64String(buf,0,count),(sequence++).ToString()).ok){Manual("Передача остановлена до загрузки файла.");return;}
    }
   }
   var upload=Stage("upload",Wire.Json(pages.Select(p=>map[p.name]).ToArray()),sequence.ToString());
   if(!upload.ok){Manual("Не удалось завершить загрузку ("+(upload.error??"нет ответа")+").");return;}
   var result=Stage("apply");
   if(!result.ok){Manual("Проверьте диалог импорта ("+(result.error??"нет ответа")+").");return;}
   for(int i=0;i<60;i++){
    Thread.Sleep(1000);
    var check=Stage("verify");
    if(check.ok){try{File.Delete(largeFile);}catch{}return;}
    if(check.error!="waiting")break;
   }
   Manual("Google не подтвердил добавление всех вкладок. Перед повтором проверьте результат.");
  }
  internal bool Unchanged(string snapshot){
   var tmp=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N")+".xlsx");
   try{
    var all=Workbook.Pages(snapshot);
    Pack.Create(snapshot,pages.Select(p=>all.Single(x=>x.name==p.name)).ToArray(),tmp,map);
    return digest.SequenceEqual(Digest(tmp));
   }finally{if(File.Exists(tmp))File.Delete(tmp);}
  }
 }
 internal sealed partial class ExcelMenu {
  static string[] Group(object app){
   dynamic x=app;
   var names=new List<string>();
   foreach(dynamic item in x.ActiveWindow.SelectedSheets){
    if((int)item.Type!=-4167)throw new Exception("Выберите только обычные листы Excel.");
    names.Add((string)item.Name);
   }
   if(names.Count==0)throw new Exception("Выберите листы Excel.");
   return names.ToArray();
  }
  static string Snapshot(object obj){
   dynamic book=obj;
   int fmt=(int)book.FileFormat;
   if(fmt!=51&&fmt!=52&&fmt!=61)throw new Exception("Для переноса группы с формулами сохраните копию книги в формате XLSX.");
   string tmp=Path.Combine(Path.GetTempPath(),"SheetBridge-"+Guid.NewGuid().ToString("N")+(fmt==52?".xlsm":".xlsx"));
   try{
    string source=book.FullName;
    if((bool)book.Saved&&File.Exists(source)){
     using(var a=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))using(var b=new FileStream(tmp,FileMode.CreateNew,FileAccess.Write))a.CopyTo(b);
    }else book.SaveCopyAs(tmp);
    return tmp;
   }catch{if(File.Exists(tmp))File.Delete(tmp);throw;}
  }
  internal void Run(TargetAction a){
   if(disposed||busy)return;
   busy=true;dynamic x=excel;string temp=null;Window owner=null;
   try{
    if(!current.Any(t=>TargetAction.Matches(a.Tab,t)))throw new Exception("Обновите список таблиц.");
    if(x.ActiveWorkbook==null||x.ActiveWindow==null)throw new Exception("Откройте книгу Excel.");
    owner=new Window((int)x.Hwnd);
    object original=x.ActiveWorkbook;dynamic book=original;
    string[] names=Group(excel);string source=book.FullName;
    if(a.Move){
     int visible=0;foreach(dynamic sh in book.Worksheets)if((int)sh.Visible==-1)visible++;
     if(!Exporter.Movable(x.ActiveSheet)||visible<=names.Length)throw new Exception("Для перемещения нужна сохранённая книга без защиты и ещё один видимый лист. Доступно копирование.");
    }
    if((int)x.CalculationState!=0)throw new Exception("Дождитесь завершения расчёта Excel. При ручном расчёте нажмите F9.");
    temp=Snapshot(original);
    var batch=new Batch(temp,names,a.Tab);
    string list=String.Join("\n",names.Take(12))+(names.Length>12?"\n…":"");
    if(!Confirm(owner,"Добавить листы с оформлением в «"+a.Tab.title+"»?\n\n"+list+"\n\nGoogle загрузит на ваш Диск отдельный XLSX с выбранными листами, включая скрытые строки и столбцы. Для невыбранных листов программа найдёт одноимённые вкладки Google. Если совпадения нет, сохранит результат Excel. Дождитесь импорта и не переключайте вкладки.\n\nСуществующие листы не заменяются."))return;
    string path=temp;
    var task=Task.Run(()=>{try{batch.Send();}finally{File.Delete(path);}});
    temp=null;
    pending=delegate(){
     if(!task.IsCompleted)return;pending=null;
     try{
      task.GetAwaiter().GetResult();
      if(batch.large){
       if(!a.Tab.Manual)Wire.Focus(a.Tab,"");else SheetWindows.Focus(a.Tab);
       Process.Start("explorer.exe","/select,\""+batch.largeFile+"\"");
       MessageBox.Show(owner,batch.reason+"\n\nЕсли открылось окно выбора места импорта, выберите «Вставить новые листы». Не заменяйте таблицу. Если загрузка ещё не началась, перетащите выделенный XLSX в «Файл → Импортировать → Добавить». Проверьте, что имена не заняты.\n\n"+batch.largeFile+"\n\n"+batch.Info()+"\nОригинал сохранён.","SheetBridge 4.2");return;
      }
      string note=batch.summary+"\n"+batch.Info()+"\nПроверьте сохранение, формулы и итоги в браузере.";
      if(!a.Move){MessageBox.Show(owner,note,"SheetBridge 4.2 • отправлено");return;}
      if(!Confirm(owner,note+"\n\nЧасть оформления и объекты Excel могут отсутствовать. Удаление исходных листов может нарушить другие ссылки.\n\nВы проверили все листы и хотите удалить их из оригинала с резервной копией?"))return;
      if(!Object.ReferenceEquals((object)x.ActiveWorkbook,original)||(string)book.FullName!=source||!names.SequenceEqual(Group(excel))||!Exporter.Movable(x.ActiveSheet))throw new Exception("Исходная книга или выделение изменились. Удаление отменено.");
      string backup=Exporter.Backup(x.ActiveSheet);
      if(!batch.Unchanged(backup))throw new Exception("Данные изменились. Удаление отменено.");
      int before=book.Sheets.Count;bool alerts=x.DisplayAlerts;
      try{x.DisplayAlerts=false;x.ActiveWindow.SelectedSheets.Delete();}finally{x.DisplayAlerts=alerts;}
      if(book.Sheets.Count!=before-names.Length)throw new Exception("Проверьте исходную книгу. Резервная копия: "+backup);
      MessageBox.Show(owner,"Проверьте ссылки перед сохранением. Резервная копия:\n"+backup,"SheetBridge 4.2");
     }catch(Exception e){MessageBox.Show(owner,e.Message,"SheetBridge 4.2",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
     finally{busy=false;RequestRefresh();}
    };
   }catch(Exception ex){MessageBox.Show(owner,ex.Message,"SheetBridge 4.2",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
   finally{if(temp!=null&&File.Exists(temp))File.Delete(temp);if(pending==null){busy=false;RequestRefresh();}}
  }
 }
}
