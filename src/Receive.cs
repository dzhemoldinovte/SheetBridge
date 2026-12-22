using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;
using System.Text.RegularExpressions;
namespace SheetBridge {
 internal sealed class ReceiveBatch : IDisposable {
  internal volatile string progress="Получаю XLSX из Google…";
  readonly string key=Guid.NewGuid().ToString("N");
  readonly string[] existing;
  readonly Tab tab;
  readonly string[] requested;
  internal string[] titles;
  internal Formulas[] stats;
  readonly List<Tuple<int,string,string>> delayed=new List<Tuple<int,string,string>>();
  bool rebind;
  readonly List<Tuple<int,string>> hiddenColumns=new List<Tuple<int,string>>();
  internal void TrackColumns(int index,XElement cols){
   foreach(var col in cols.Elements(cols.Name.Namespace+"col")){
    if((bool?)col.Attribute("hidden")!=true)continue;
    int start=(int)col.Attribute("min"),end=(int)col.Attribute("max");
    if(start<1||start>end||end>16384)throw new IOException("Недопустимый диапазон столбцов.");
    col.SetAttributeValue("customWidth",1);
    hiddenColumns.Add(Tuple.Create(index,Workbook.Column(start)+":"+Workbook.Column(end)));
   }
  }
  string Temp(string suffix){return Path.Combine(Path.GetTempPath(),"SheetBridge-"+key+suffix+".xlsx");}
  internal string Ready{get{return Temp("-selected");}}
  internal ReceiveBatch(Tab source,string[] names,string[] destination){
   tab=source;requested=names;existing=destination;
  }
  static void Delete(string path){try{File.Delete(path);}catch{}}
  public void Dispose(){Delete(Ready);Delete(Temp("-source"));}
  internal bool Postpone(int sheet,string address,string expr){
   // Resolve references into an existing Excel worksheet after the group copy.
   // Opening these in the staging workbook would produce a broken external link.
   if(!rebind||!expr.Contains("!"))return false;
   if(!Regex.IsMatch(address,@"^[A-Z]{1,3}[1-9]\d{0,6}$"))throw new Exception("Ошибка адреса ячейки.");
   delayed.Add(Tuple.Create(sheet,address,expr));return true;
  }
  Reply Request(string phase,string part="",string data=""){
   var r=Wire.Stage(tab,phase,part,key,data);
   if(r.ok)return r;
   switch(r.error){
    case "selection":throw new Exception("В Google откройте нужный лист или выберите его через значок SheetBridge.");
    case "changed":throw new Exception("Таблица изменилась. Выберите её заново.");
    case "size":throw new Exception("Экспорт Google больше 64 МБ.");
    case "access":case "export-403":throw new Exception("Проверьте доступ к скачиванию XLSX в Google.");
    default:throw new Exception("Не удалось получить XLSX из Google ("+(r.error??"нет ответа")+"). Проверьте доступ и расширение 4.4.");
   }
  }
  internal void Fetch(){
   var source=Temp("-source");
   try{
    Reply info=Request("exportBook","",requested==null?"":Wire.Json(requested));
    try{
     if(String.IsNullOrEmpty(info.created)||!Path.IsPathRooted(info.created)||Path.GetFileName(info.created)!="SheetBridge-"+key+".xlsx")
      throw new IOException("Не удалось проверить имя загруженной книги.");
     progress="Читаю скачанные листы…";
     using(var from=new FileStream(info.created,FileMode.Open,FileAccess.Read,FileShare.Read)){
      if(from.Length<4||from.Length>64*1024*1024)throw new IOException("Недопустимый размер файла.");
      using(var f=new FileStream(source,FileMode.CreateNew,FileAccess.Write))from.CopyTo(f);
     }
    }finally{try{Wire.Stage(tab,"exportEnd","",key,"");}catch{}}
    progress="Проверяю формулы и форматирование…";
    Prepare(source,info.names);
   }finally{Delete(source);}
  }

  void Prepare(string file,string[] names){
   using(var zip=Workbook.Open(file)){
    if(zip.Entries.Count>20000||zip.Entries.Sum(e=>e.Length)>1024L*1024*1024)throw new Exception("Слишком большой объём данных XLSX.");
   }
   if(names==null||names.Length==0||names.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=names.Length||requested!=null&&!requested.SequenceEqual(names))throw new Exception("Проверьте выбранные листы.");
   var all=Workbook.Pages(file);
   var selected=all.Where(p=>names.Contains(p.name,StringComparer.Ordinal)).ToArray();
   if(selected.Length!=names.Length)throw new Exception("Google изменил имена листов при экспорте. Проверьте длину имён (до 31 символа) и допустимые символы Excel.");
   var map=Batch.BuildMap(selected,all,existing);
   titles=selected.Select(p=>map[p.name]).ToArray();
   if(titles.Any(n=>n.Length>31||n.IndexOfAny("[]:*?/\\".ToCharArray())>=0||n.StartsWith("'")||n.EndsWith("'")))throw new Exception("Имя листа недопустимо в Excel.");
   rebind=map.Count>selected.Length;
   stats=Pack.Create(file,selected,Ready,map,this);
  }
  internal static string[] Names(object wb){
   var names=new List<string>();
   foreach(dynamic sh in ((dynamic)wb).Sheets)names.Add((string)sh.Name);
   return names.ToArray();
  }
  internal string Insert(object app,object wb){
   dynamic x=app,book=wb;
   if(!Object.ReferenceEquals((object)x.ActiveWorkbook,wb)||!existing.SequenceEqual(Names(wb))||book.ProtectStructure||book.ReadOnly)
    throw new Exception("Книга Excel изменилась или защищена. Повторите копирование.");
   bool events=x.EnableEvents,alerts=x.DisplayAlerts,paint=x.ScreenUpdating;
   int security=(int)x.AutomationSecurity;
   dynamic temp=null;int failed=0;
   try{
    x.EnableEvents=false;x.ScreenUpdating=false;x.DisplayAlerts=false;x.AutomationSecurity=3;
    temp=x.Workbooks.Open(Ready,0,true,Type.Missing,Type.Missing,Type.Missing,true,Type.Missing,Type.Missing,Type.Missing,false,Type.Missing,false);
    if(!titles.SequenceEqual(Names((object)temp))||temp.LinkSources(1)!=null)throw new Exception("Excel не смог открыть листы без внешних ссылок.");
    temp.Worksheets.Copy(Type.Missing,book.Sheets[existing.Length]);
    if(!existing.Concat(titles).SequenceEqual(Names(wb)))throw new Exception("Проверьте добавленные листы перед повтором.");
    temp.Close(false);temp=null;
    book.Activate();
    dynamic first=book.Worksheets[titles[0]];
    first.Select(true);
    // Excel may discard the hidden flag for default-width columns during Copy.
    foreach(var item in hiddenColumns){
     dynamic columns=book.Worksheets[titles[item.Item1]].Range[item.Item2].EntireColumn;
     columns.Hidden=true;
     if(!Object.Equals((object)columns.Hidden,true))throw new Exception("Проверьте видимость столбцов "+item.Item2+".");
    }
    foreach(var item in delayed){
     try{book.Worksheets[titles[item.Item1]].Range[item.Item2].Formula="="+item.Item3;}
     catch{failed++;}
    }
    foreach(string title in titles)book.Worksheets[title].Calculate();
    return "Из Google добавлено листов — "+titles.Length+". Формул — "+(stats.Sum(s=>s.live)-failed)+". Заменено значениями — "+(stats.Sum(s=>s.fixedCount)+failed)+".";
   }finally{
    try{if(temp!=null)temp.Close(false);}catch{}
    try{x.AutomationSecurity=security;}catch{}
    try{x.DisplayAlerts=alerts;}catch{}
    try{x.ScreenUpdating=paint;}catch{}
    try{x.EnableEvents=events;}catch{}
   }
  }
#if TEST
  internal static void Test(string file){
   var s=new[]{"Сводка"};
   using(var b=new ReceiveBatch(null,s,new[]{"Продажи","Сводка"})){
    b.Prepare(file,s);
    if(b.hiddenColumns.Single().Item2!="C:C"||b.delayed.Count!=4||b.titles.Single()!="Сводка (2)"||b.stats[0].live!=5||b.delayed[0].Item3.IndexOf("'Продажи'!$B$2")<0)throw new Exception("rebind failed");
    using(var z=Workbook.Open(b.Ready)){
     var doc=Workbook.Read(z,"xl/worksheets/sheet1.xml");
     XNamespace n=doc.Root.Name.Namespace;
     if(doc.Descendants(n+"f").Count()!=1||!doc.Descendants(n+"mergeCell").Any()||!doc.Descendants(n+"row").Any(x=>(string)x.Attribute("hidden")=="1"))throw new Exception("staging failed");
    }
   }
   using(var b=new ReceiveBatch(null,s,new string[0])){
    b.Prepare(file,s);if(b.delayed.Count!=0||b.stats[0].fixedCount!=4)throw new Exception("missing source");
   }
   using(var b=new ReceiveBatch(null,null,new[]{"Продажи"})){
    b.Prepare(file,new[]{"Продажи","Сводка"});
    if(b.delayed.Count!=0||!b.stats[1].references.Contains("Продажи (2)"))throw new Exception("group");
   }
   Console.WriteLine("OK Google to Excel: group, local rebind, missing source fallback, layout");
  }
#endif
 }
 internal sealed partial class ExcelMenu {
  void Receive(Tab source,string[] selected){
   if(busy||disposed)return;
   busy=true;
   try{
    dynamic x=excel;
    object original=x.ActiveWorkbook;
    if(original==null)throw new Exception("Откройте книгу Excel.");
    if((bool)x.ActiveWorkbook.ProtectStructure||(bool)x.ActiveWorkbook.ReadOnly)throw new Exception("Нужна доступная для редактирования книга без защиты структуры.");
    if(!current.Any(t=>TargetAction.Matches(source,t))||source.Manual)throw new Exception("Обновите список открытых таблиц.");
    var batch=new ReceiveBatch(source,selected,ReceiveBatch.Names(original));
    ShowStatus(batch.progress);
    var task=Task.Run(()=>batch.Fetch());
    pending=delegate(){
     if(!task.IsCompleted){ShowStatus(batch.progress);return;}
     pending=null;
     try{
      task.GetAwaiter().GetResult();
      ShowStatus("Добавляю листы в Excel…");
      ShowStatus(batch.Insert(excel,original),9);
     }catch(Exception e){ShowStatus("Проверьте перенос из Google. "+e.Message,35);}
     finally{batch.Dispose();busy=false;RequestRefresh();}
    };
    task.ContinueWith(t=>{if(disposed)batch.Dispose();});
   }catch(Exception e){busy=false;ShowStatus(e.Message,25);}
  }
 }
}

