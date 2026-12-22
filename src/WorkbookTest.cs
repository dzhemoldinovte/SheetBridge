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
  internal static void Run(){
   string file="Example.xlsx";Create(file);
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
