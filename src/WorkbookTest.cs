using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using System.Text.RegularExpressions;
using System.Linq;
namespace SheetBridge {
 internal static class WorkbookTest {
  static void Assert(bool b,string msg){if(!b)throw new Exception(msg);Console.WriteLine("OK "+msg);}
  static void Write(ZipArchive z,string path,string text){using(var w=new StreamWriter(z.CreateEntry(path).Open(),new UTF8Encoding(false)))w.Write(text);}
  static void Create(string file){
   const string ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
   const string rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
   const string pkg="http://schemas.openxmlformats.org/package/2006/relationships";
   using(var stream=File.Create(file))using(var z=new ZipArchive(stream,ZipArchiveMode.Create)){
    Write(z,"[Content_Types].xml","<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/><Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/><Override PartName='/xl/worksheets/sheet2.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/><Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/><Override PartName='/xl/sharedStrings.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'/></Types>");
    Write(z,"_rels/.rels","<Relationships xmlns='"+pkg+"'><Relationship Id='rId1' Type='"+rel+"/officeDocument' Target='xl/workbook.xml'/></Relationships>");
    Write(z,"xl/workbook.xml","<workbook xmlns='"+ns+"' xmlns:r='"+rel+"'><sheets><sheet name='Продажи' sheetId='1' r:id='r1'/><sheet name='Сводка' sheetId='2' r:id='r2'/></sheets></workbook>");
    Write(z,"xl/_rels/workbook.xml.rels","<Relationships xmlns='"+pkg+"'><Relationship Id='r1' Type='"+rel+"/worksheet' Target='worksheets/sheet1.xml'/><Relationship Id='r2' Type='"+rel+"/worksheet' Target='/xl/worksheets/sheet2.xml'/><Relationship Id='r3' Type='"+rel+"/styles' Target='styles.xml'/><Relationship Id='r4' Type='"+rel+"/sharedStrings' Target='sharedStrings.xml'/></Relationships>");
    Write(z,"xl/sharedStrings.xml","<sst xmlns='"+ns+"' count='1' uniqueCount='1'><si><r><t xml:space='preserve'>Жилой </t></r><r><t>комплекс</t></r></si></sst>");
    Write(z,"xl/styles.xml","<styleSheet xmlns='"+ns+"'><fonts count='2'><font><sz val='11'/></font><font><b/><color rgb='FF006F55'/></font></fonts><fills count='2'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill></fills><borders count='1'><border/></borders><cellStyleXfs count='1'><xf numFmtId='0' fontId='0' fillId='0' borderId='0'/></cellStyleXfs><cellXfs count='4'><xf numFmtId='0' fontId='0' fillId='0' borderId='0' xfId='0'/><xf fontId='1' applyFont='1' xfId='0'/><xf numFmtId='10' applyNumberFormat='1' xfId='0'/><xf numFmtId='14' applyNumberFormat='1' xfId='0'/></cellXfs></styleSheet>");
    Write(z,"xl/worksheets/sheet1.xml","<worksheet xmlns='"+ns+"'><sheetData><row r='1'><c r='A1' t='s' s='1'><v>0</v></c><c r='B1' t='inlineStr' s='1'><is><t>Сделки</t></is></c><c r='C1' t='inlineStr' s='1'><is><t>Доля</t></is></c><c r='D1' t='inlineStr' s='1'><is><t>Площадь, м²</t></is></c></row><row r='2'><c r='A2' t='inlineStr'><is><t>Пример 1</t></is></c><c r='B2'><v>35</v></c><c r='C2' s='2'><f>B2/B4</f><v>0.35</v></c><c r='D2'><v>1622.5</v></c></row><row r='3'><c r='A3' t='inlineStr'><is><t>Пример 2</t></is></c><c r='B3'><v>65</v></c><c r='C3' s='2'><f>B3/B4</f><v>0.65</v></c><c r='D3'><v>3031</v></c></row><row r='4'><c r='A4' t='inlineStr'><is><t>Итого</t></is></c><c r='B4'><f>SUM(B2:B3)</f><v>100</v></c><c r='C4' s='2'><f>SUM(C2:C3)</f><v>1</v></c><c r='D4'><f>SUM(D2:D3)</f><v>4653.5</v></c></row></sheetData></worksheet>");
    Write(z,"xl/worksheets/sheet2.xml","<worksheet xmlns='"+ns+"'><sheetData><row r='2'><c r='B2' s='3'><v>45292</v></c><c r='D2' t='inlineStr'><is><t>Тест &amp; проверка</t></is></c></row></sheetData></worksheet>");
   }
  }
  static void Links(string file){
   var path=Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N")+".xlsx");
   var export=path+".xlsx";
   try{
    File.Copy(file,path);
    using(var io=File.Open(path,FileMode.Open,FileAccess.ReadWrite))
    using(var zip=new ZipArchive(io,ZipArchiveMode.Update)){
     const string ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
     zip.GetEntry("xl/worksheets/sheet2.xml").Delete();
     Write(zip,"xl/worksheets/sheet2.xml","<worksheet xmlns='"+ns+"'><sheetViews><sheetView workbookViewId='0' zoomScale='160'/></sheetViews><cols><col min='1' max='1' width='36' customWidth='1'/><col min='2' max='2' width='22' customWidth='1'/><col min='3' max='3' width='24' customWidth='1' hidden='1'/></cols><sheetData><row r='1' ht='24' customHeight='1'><c r='A1' t='inlineStr' s='1'><is><t>Проверка связей</t></is></c></row><row r='2'><c r='A2' t='inlineStr'><is><t>Сделки первого проекта</t></is></c><c r='B2'><f>'Продажи'!$B$2</f><v>35</v></c></row><row r='3'><c r='A3' t='inlineStr'><is><t>Сумма по двум проектам</t></is></c><c r='B3'><f>SUM(Продажи!B2:B3)</f><v>100</v></c></row><row r='4'><c r='A4' t='inlineStr'><is><t>Доля первого проекта</t></is></c><c r='B4' s='2'><f>B2/B3</f><v>0.35</v></c></row><row r='5' outlineLevel='1'><c r='A5' t='inlineStr'><is><t>Проверка суммы</t></is></c><c r='B5'><f>Продажи!B2+Продажи!B3</f><v>100</v></c></row><row r='6' hidden='1'><c r='A6' t='inlineStr'><is><t>Скрытая строка</t></is></c><c r='B6'><f>Продажи!B3</f><v>65</v></c></row></sheetData><mergeCells count='1'><mergeCell ref='A1:B1'/></mergeCells></worksheet>");
    }
    CheckTransfer(path);
    var all=Workbook.Pages(path);var one=all.Skip(1).ToArray();
    var map=Batch.BuildMap(one,all,new[]{"Продажи","Сводка"});
    Assert(map["Сводка"]=="Сводка (2)"&&map["ПРОДАЖИ"]=="Продажи","reuse existing tab and rename incoming report");
    ReceiveBatch.Test(path);var stats=Pack.Create(path,one,export,map).Single();
    Assert(stats.live==5&&stats.linked==4&&stats.references.SetEquals(new[]{"Продажи"}),"live links to omitted source");
    Assert(Workbook.Pages(export).Length==1,"omit source data");
    using(var z=Workbook.Open(export)){
     var doc=Workbook.Read(z,"xl/worksheets/sheet1.xml");
     var n=doc.Root.Name.Namespace;
     Assert(doc.Descendants(n+"f").Any(x=>x.Value.Contains("'Продажи'!$B$2"))&&doc.Descendants(n+"f").Any(x=>x.Value.Contains("'Продажи'!B2:B3")),"absolute and range references");
     Assert(doc.Descendants(n+"mergeCell").Count()==1&&doc.Descendants(n+"col").Any(x=>(string)x.Attribute("hidden")=="1")&&doc.Descendants(n+"row").Any(x=>(string)x.Attribute("outlineLevel")=="1"),"merged header, hidden column and row group");
    }
    File.Delete(export);
    var both=Batch.BuildMap(all,all,new[]{"Продажи","Сводка","Продажи (2)"});
    Assert(both["Продажи"]=="Продажи (3)"&&Pack.Create(path,all,export,both)[1].references.Contains("Продажи (3)"),"selected source wins");
    File.Delete(export);
    var missing=Batch.BuildMap(one,all,new[]{"Продажи 2","Продажи (2)"});
    var absent=Pack.Create(path,one,export,missing).Single();
    Assert(absent.live==1&&absent.fixedCount==4&&absent.references.Count==0,"missing source becomes cached values");
    var fake=new Page{name="Дом 'А'"};
    var other=Batch.BuildMap(one,all.Concat(new[]{fake}).ToArray(),new[]{"ДОМ 'А'","Продажи","Архив"});
    var rules=new Formulas(other,"Сводка",false);
    Func<string,string> calc=s=>rules.ConvertCell(new XElement("c",new XElement("f",s),new XElement("v","12")),2,2);
    Assert(calc("'Дом ''А'''!A1+Продажи!B2").Contains("'ДОМ ''А'''!A1"),"escaped apostrophes and case");
    Assert(calc("'[1]Продажи'!B2")==null&&calc("Продажи!B2+Архив!A1")==null&&calc("INDIRECT(\"Продажи!A1\")")==null,"reject external, unknown and dynamic references");
    Assert(calc("\"Продажи!B2\"").Contains("\"Продажи!B2\""),"reference-like string stays literal");
    if(Environment.GetEnvironmentVariable("SHEETBRIDGE_DEMO")=="1")File.Copy(path,"Link-Test.xlsx",false);
   }finally{File.Delete(export);File.Delete(path);}
  }
  static void CheckTransfer(string path){
   var saved=Wire.Home;
   var bytes=File.ReadAllBytes(path);
   Wire.Home=Path.Combine(Path.GetTempPath(),"Тест Дашборд "+Guid.NewGuid().ToString("N"));
   Directory.CreateDirectory(Wire.Home);
   try{
    var sample=Path.Combine(Wire.Home,"Свод 2027.xlsm");
    File.Copy(path,sample);
    var info=new FileInfo(sample);
    string copy=TransferWindow.CopyFile(sample,info.LastWriteTimeUtc,info.Length);
    try{Assert(bytes.SequenceEqual(File.ReadAllBytes(copy)),"Cyrillic path and snapshot");}finally{File.Delete(copy);}
    bool rejected=false;
    try{TransferWindow.CopyFile(sample,info.LastWriteTimeUtc,info.Length+1);}catch{rejected=true;}
    Assert(rejected,"changed source rejected");
    using(var window=new TransferWindow(null,"::test::")){
     window.Opacity=0;window.ShowInTaskbar=false;window.Show();window.Open(sample);
     var list=window.Controls.OfType<System.Windows.Forms.CheckedListBox>().Single();
     Assert(list.Items.Count==2&&list.CheckedItems.Count==1,"desktop reads worksheets without Excel");
     window.Controls.OfType<System.Windows.Forms.Button>().First(b=>b.Text=="Выбрать все").PerformClick();
     Assert(list.CheckedItems.Count==2,"desktop multiselect");
     using(var bmp=new System.Drawing.Bitmap(window.Width,window.Height)){
      window.DrawToBitmap(bmp,new System.Drawing.Rectangle(0,0,bmp.Width,bmp.Height));bmp.Save("../transfer.png");
     }
     window.Open("example.xls");Assert(list.Items.Count==0,"legacy input clears prior selection");
     string broken=sample+".xlsx";File.WriteAllText(broken,"broken");window.Open(broken);
     File.Delete(broken);Assert(list.Items.Count==0,"bad file handled and released");
    }
    File.Delete(sample);
    foreach(var fail in new[]{"ok","manual","plan","chunk","upload","apply","verify","empty"}){
     var batch=new Batch(path,new[]{"Продажи","Сводка"},new Tab{window=fail=="manual"?1:0});
     int calls=0,applied=0;
     using(var data=new MemoryStream()){
      batch.simulate=(op,payload,details)=>{
       calls++;if(op=="apply")applied++;
       if(op==fail)return new Reply{error="changed"};
       if(op=="plan")return new Reply{ok=true,names=fail=="empty"?new string[0]:new[]{"Продажи"}};
       if(op=="chunk"){var part=Convert.FromBase64String(payload);data.Write(part,0,part.Length);}
       if(op=="upload"){
        Assert(data.ToArray().SequenceEqual(File.ReadAllBytes(batch.largeFile)),"chunk content");
        Assert(Wire.Read<string[]>(payload).SequenceEqual(new[]{"Продажи (2)","Сводка"}),"upload order");
       }
       return new Reply{ok=true};
      };
      batch.Send();
      bool ok=fail=="ok";
      Assert(batch.verified==ok&&batch.large!=ok&&File.Exists(batch.largeFile)!=ok&&applied==(ok||fail=="apply"||fail=="verify"?1:0)&&
        (fail!="manual"||calls==0)&&batch.stats[1].linked==4,"transfer "+fail+" and no duplicate apply");
      if(!ok){Assert(Workbook.Pages(batch.largeFile).Length==2,"usable fallback XLSX");File.Delete(batch.largeFile);}
      else Assert(batch.Unchanged(path),"unchanged before removal");
     }
    }
    Assert(bytes.SequenceEqual(File.ReadAllBytes(path)),"no changes in original");
    foreach(var selection in new[]{new[]{"Сводка","Сводка"},new[]{"Отсутствует"},new string[0]}){
     bool refused=false;try{new Batch(path,selection,new Tab());}catch{refused=true;}Assert(refused,"invalid sheet selection blocked");
    }
   }finally{
    var dir=Wire.Home;Wire.Home=saved;
    if(Directory.Exists(Path.Combine(dir,"Exports")))Directory.Delete(Path.Combine(dir,"Exports"));
    Directory.Delete(dir);
   }
  }
  internal static void Run(){
   Assert(Wire.Origins().Contains("chrome-extension://"+Wire.Id+"/")&&Wire.Origins().All(v=>Regex.IsMatch(v,@"\Achrome-extension://[a-p]{32}/\z")),"explicit extension origin allowlist");
   Assert(Welcome.Pick(new[]{"Default"},"")==0&&Welcome.Pick(new[]{"Default","Profile 1"},"")==-1&&Welcome.Pick(new[]{"Default","Profile 1"},"Profile 1")==1,"setup uses single or saved profile, no guessing");
   using(var setup=new Welcome(()=>{},null)){
    setup.Opacity=0;setup.ShowInTaskbar=false;setup.Show();
    Assert(setup.Controls.OfType<System.Windows.Forms.Button>().Any(button=>button.Text=="Установить и открыть Edge"),"one setup button");
    using(var picture=new System.Drawing.Bitmap(setup.Width,setup.Height)){
     setup.DrawToBitmap(picture,new System.Drawing.Rectangle(0,0,picture.Width,picture.Height));picture.Save("../welcome.png");
    }
   }
   Assert(EdgeStart.Valid("Default")&&EdgeStart.Args("Profile 3")=="--profile-directory=\"Profile 3\"","Edge profile shortcut arguments");
   Assert(!new[]{"Guest Profile","System Profile","../Default","Profile 1\" --extra","Profile 1\n","","Default ",null}.Any(EdgeStart.Valid),"reject transient profiles and invalid flags");
   string file="Example.xlsx";Create(file);Links(file);
   var pages=Workbook.Pages(file);
   Assert(pages.Length==2&&pages[1].name=="Сводка","load workbook + relationships");
   var a=Workbook.Load(file,pages[0],true);var b=Workbook.Load(file,pages[1],false);
   Assert(a.rows==4&&a.cols==4&&a.formulas==5&&a.plain.Contains("Жилой комплекс")&&a.plain.Contains("100%\t4653,5"),"numbers, formulas, rich text, percentages and totals");
   Assert(a.html.Contains("font-weight:bold")&&a.html.Contains("sb-"+a.marker)&&!b.html.Contains("font-weight:bold")&&b.plain.Contains("01.01.2024")&&b.plain.StartsWith("\t\t\t\r\n\t")&&b.html.Contains("&amp;"),"style, dates, escaping and blank ranges");
   var cf=a.CFHtml();var bytes=Encoding.UTF8.GetBytes(cf);
   Assert(cf.All(c=>c<128)&&System.Net.WebUtility.HtmlDecode(cf).Contains("Жилой комплекс")&&System.Net.WebUtility.HtmlDecode(cf).Contains("Площадь, м²"),"clipboard Cyrillic and superscript after ANSI conversion");
   var off=Regex.Matches(cf,":([0-9]{10})").Cast<Match>().Select(m=>Int32.Parse(m.Groups[1].Value)).ToArray();
   Assert(off[1]==bytes.Length&&Encoding.UTF8.GetString(bytes,off[2],off[3]-off[2])==a.html,"clipboard UTF-8 byte offsets");
   Assert(Desk.Outcome(new Reply{error="manual",created="Новый"}).Contains("Ctrl+V"),"browser fallback");
   using(var app=new Desk(null,null,"::test::")){
    app.Opacity=0;app.ShowInTaskbar=false;app.Show();app.ShowTest(a);
    using(var bmp=new System.Drawing.Bitmap(app.Width,app.Height)){
     app.DrawToBitmap(bmp,new System.Drawing.Rectangle(0,0,bmp.Width,bmp.Height));bmp.Save("../desk.png");
    }
   }
  }
 }
}
