using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Threading;
using System.Collections.Generic;
using System.Threading.Tasks;
namespace SheetBridge {
 internal sealed class Batch {
  internal string file,largeFile,summary="";
  internal Tab target;
  internal Page[] pages;
  internal Formulas[] stats;
  internal volatile string progress="Проверяю вкладки Google…";
  internal bool large,verified;
  internal string reason="";
  readonly string marker=Guid.NewGuid().ToString("N");
  Dictionary<string,string> map;
  byte[] digest;
  internal Batch(string path,string[] order,Tab tab){
   file=path;target=tab;
   var all=Workbook.Pages(path);
   if(order.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=order.Length||order.Any(n=>!all.Any(p=>p.name==n)))
    throw new Exception("Изменились названия или видимость листов. Снова выберите книгу и листы.");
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
#if TEST
  internal Func<string,string,string,Reply> simulate;
#endif
  Reply Stage(string op,string payload="",string details=""){
#if TEST
   if(simulate!=null)return simulate(op,payload,details);
#endif
   return Wire.Stage(target,op,details,marker,payload);
  }
  static string Explain(string code){
   switch(code){
    case "access":return "Проверьте право редактирования и доступ расширения к docs.google.com.";
    case "target":case "changed":case "closed":case "sleep":return "Откройте нужную таблицу заново и обновите список.";
    case "dialog":case "focus":case "layout":return "Откройте таблицу, закройте диалоги и дождитесь загрузки вкладок.";
    case "picker-permission":return "Разрешите SheetBridge работать с docs.google.com в настройках расширения.";
    case "picker-loading":case "picker-tab":case "picker":return "Окно загрузки Google не открылось вовремя.";
    case "insert-option":case "insert-check":return "Не удалось безопасно выбрать добавление новых листов. Не заменяйте таблицу.";
    case "busy":return "Завершите предыдущую передачу.";
    case null:case "":return "Откройте значок расширения и обновите список таблиц.";
    default:return "Проверьте окно импорта в браузере. Код — "+code+".";
   }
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
   if(target.Manual)Manual("Нет прямой связи с расширением. Нажмите «Другие способы переноса» → «Подключить браузер».");
   else{
    var plan=Stage("plan");
    if(plan.ok&&plan.names!=null&&plan.names.Length>0&&!plan.names.Any(String.IsNullOrWhiteSpace)&&plan.names.Distinct(StringComparer.OrdinalIgnoreCase).Count()==plan.names.Length){
     map=BuildMap(pages,Workbook.Pages(file),plan.names);
    }else Manual("Не удалось проверить листы назначения. "+Explain(plan.error));
   }
   var dir=Path.Combine(Wire.Home,"Exports");Directory.CreateDirectory(dir);
   largeFile=Path.Combine(dir,"SheetBridge-"+marker.Substring(0,12)+".xlsx");
   progress="Подготавливаю листы и формулы…";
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
     progress="Передаю файл в браузер… "+(100*s.Position/s.Length)+"%";
     if(!Stage("chunk",Convert.ToBase64String(buf,0,count),(sequence++).ToString()).ok){Manual("Передача остановлена до загрузки файла.");return;}
    }
   }
   progress="Загружаю в Google Таблицы…";
   var upload=Stage("upload",Wire.Json(pages.Select(p=>map[p.name]).ToArray()),sequence.ToString());
   if(!upload.ok){Manual("Не удалось завершить загрузку. "+Explain(upload.error));return;}
   progress="Добавляю новые листы…";
   var result=Stage("apply");
   if(!result.ok){Manual("Проверьте диалог импорта перед повтором. "+Explain(result.error));return;}
   progress="Проверяю появление листов…";
   for(int i=0;i<60;i++){
    Thread.Sleep(1000);
    var check=Stage("verify");
    if(check.ok&&String.IsNullOrEmpty(check.error)){verified=true;try{File.Delete(largeFile);}catch{}return;}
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
  internal static string[] Group(object app){
   dynamic x=app;
   var names=new List<string>();
   foreach(dynamic item in x.ActiveWindow.SelectedSheets){
    if((int)item.Type!=-4167)throw new Exception("Выберите только обычные листы Excel.");
    names.Add((string)item.Name);
   }
   if(names.Count==0)throw new Exception("Выберите листы Excel.");
   return names.ToArray();
  }
  internal static string Snapshot(object obj){
   dynamic book=obj;
   int fmt=(int)book.FileFormat;
   if(fmt!=51&&fmt!=52&&fmt!=61)throw new Exception("Для переноса группы с формулами сохраните копию книги в формате XLSX.");
   string tmp=Path.Combine(Path.GetTempPath(),"SheetBridge-"+Guid.NewGuid().ToString("N")+(fmt==52?".xlsm":".xlsx"));
   try{
    string source=book.FullName;
    if((bool)book.Saved&&File.Exists(source)){
     var info=new FileInfo(source);
     return TransferWindow.CopyFile(source,info.LastWriteTimeUtc,info.Length);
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
    lastExport=null;signature=null;
    ShowStatus("Готовлю копию для «"+a.Tab.title+"»…");
    temp=Snapshot(original);
    var batch=new Batch(temp,names,a.Tab);
    string path=temp;
    ShowStatus(batch.progress);
    var task=Task.Run(()=>{try{batch.Send();}finally{File.Delete(path);}});
    temp=null;
    pending=delegate(){
     if(!task.IsCompleted){ShowStatus(batch.progress);return;}pending=null;
     try{
      task.GetAwaiter().GetResult();
      if(batch.large||!batch.verified){
       lastExport=batch.largeFile;
       signature=null;
       Problem(batch.reason+"\n\nПроверьте, появились ли вкладки в Google. Исходные листы сохранены. Если вкладок нет, выберите в Google «Файл → Импортировать → Загрузка → Вставить новые листы». Файл доступен в меню переноса Excel.\n"+lastExport);
       return;
      }
      string done="Скопировано листов — "+names.Length+". Формул — "+batch.stats.Sum(s=>s.live)+". Заменено значениями — "+batch.stats.Sum(s=>s.fixedCount)+".";
      int sourceErrors=batch.stats.Sum(s=>s.sourceErrors);
      if(sourceErrors>0)done+=" Ошибок в исходных данных — "+sourceErrors+".";
      if(!a.Move){ShowStatus(done,sourceErrors>0?25:8);return;}
      if(sourceErrors>0){Problem(done+" Удаление пропущено. Проверьте ячейки с ошибками в Excel.");return;}
      string note="В таблицу «"+a.Tab.title+"» добавлено листов — "+names.Length+".\n"+String.Join("\n",batch.summary.Split('\n').Take(8))+(names.Length>8?"\n…":"");
      ShowStatus(done+" Оригинал сохранён.",8);
      if(!Confirm(owner,note+"\n"+batch.Info()+"\n\nУдалить исходные листы из Excel с резервной копией?\n\nПроверьте результат в Google. Другие формулы Excel могут потерять ссылки. Если выбрать «Нет», обе копии останутся на месте."))return;
      if(!Object.ReferenceEquals((object)x.ActiveWorkbook,original)||(string)book.FullName!=source||!names.SequenceEqual(Group(excel))||!Exporter.Movable(x.ActiveSheet))throw new Exception("Исходная книга или выделение изменились. Удаление отменено.");
      string backup=Exporter.Backup(x.ActiveSheet);
      if(!batch.Unchanged(backup))throw new Exception("Данные изменились. Удаление отменено.");
      int before=book.Sheets.Count;bool alerts=x.DisplayAlerts;
      try{x.DisplayAlerts=false;x.ActiveWindow.SelectedSheets.Delete();}finally{x.DisplayAlerts=alerts;}
      if(book.Sheets.Count!=before-names.Length)throw new Exception("Проверьте исходную книгу. Резервная копия: "+backup);
      ShowStatus("Перемещено листов — "+names.Length+". Книга не сохранена. Резервная копия — "+backup,15);
     }catch(Exception e){Problem("Проверьте результат переноса. "+TransferWindow.Friendly(e));}
     finally{busy=false;RequestRefresh();}
    };
   }catch(Exception ex){Problem("Перенос не начат. "+TransferWindow.Friendly(ex));}
   finally{if(temp!=null)try{File.Delete(temp);}catch{}if(pending==null){busy=false;RequestRefresh();}}
  }
 }
}
