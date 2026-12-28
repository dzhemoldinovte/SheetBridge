using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using System.Net;
using System.Windows.Forms;
using System.Text.RegularExpressions;
namespace SheetBridge {
 internal sealed class Page {
  public string name,part;
  public override string ToString(){return name;}
 }
 internal sealed class Packet {
  public string marker=Guid.NewGuid().ToString("N"),plain,html;
  public int rows,cols,formulas,nonEmpty;
  public bool hidden;
  public string[,] sample=new string[4,5];
  public string CFHtml(){
   const string template="Version:1.0\r\nStartHTML:{0:D10}\r\nEndHTML:{1:D10}\r\nStartFragment:{2:D10}\r\nEndFragment:{3:D10}\r\n";
   string start="<html><head><meta charset=\"utf-8\"></head><body><!--StartFragment-->",end="<!--EndFragment--></body></html>";
   int a=String.Format(template,0,0,0,0).Length,b=a+Encoding.UTF8.GetByteCount(start),c=b+Encoding.UTF8.GetByteCount(html),d=c+Encoding.UTF8.GetByteCount(end);
   return String.Format(template,a,d,b,c)+start+html+end;
  }
  public void Copy(){
   var data=new DataObject();data.SetData(DataFormats.UnicodeText,plain);data.SetData(DataFormats.Html,CFHtml());Clipboard.SetDataObject(data,true,8,90);
  }
 }
 internal static class Workbook {
  static readonly CultureInfo inv=CultureInfo.InvariantCulture;
  static readonly CultureInfo ru=CultureInfo.GetCultureInfo("ru-RU");
  static string Attr(XElement x,string name,string def=""){return x==null?def:(string)x.Attribute(name)??def;}
  static int Num(string v,int def=0){int n;return Int32.TryParse(v,out n)?n:def;}
  // WinForms on .NET Framework can serialize HTML strings using the Windows
  // ANSI code page. Numeric HTML references survive every clipboard code page.
  static string Enc(string s){
   string encoded=WebUtility.HtmlEncode(s);
   StringBuilder buf=null;
   for(int i=0;i<encoded.Length;i++){
    char ch=encoded[i];
    if(ch<128){if(buf!=null)buf.Append(ch);continue;}
    if(buf==null)buf=new StringBuilder(encoded.Length+20).Append(encoded,0,i);
    int scalar=Char.ConvertToUtf32(encoded,i);
    if(scalar>65535)i++;
    buf.Append("&#").Append(scalar.ToString(inv)).Append(';');
   }
   return buf==null?encoded:buf.ToString();
  }
  internal static XDocument Read(ZipArchive z,string path,bool optional=false){
   var e=z.GetEntry(path);
   if(e==null&&optional)return null;
   if(e==null||e.Length>48000000)throw new Exception("Повреждённая или слишком большая часть XLSX. Откройте книгу в Excel и выберите нужный лист.");
   using(var stream=e.Open())using(var xml=XmlReader.Create(stream,new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,MaxCharactersInDocument=48000000}))return XDocument.Load(xml);
  }
  internal static ZipArchive Open(string file){var input=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
   try{return new ZipArchive(input,ZipArchiveMode.Read,false);}catch{input.Dispose();throw;}}
  internal static Page[] Pages(string file){
   using(var z=Open(file)){
    var book=Read(z,"xl/workbook.xml");XNamespace ns=book.Root.Name.Namespace;
    if(ns.NamespaceName!="http://schemas.openxmlformats.org/spreadsheetml/2006/main")
     throw new Exception("Сохраните копию как «Книга Excel (*.xlsx)» без строгого режима Open XML.");
    var links=Read(z,"xl/_rels/workbook.xml.rels").Root.Elements().Where(x=>Attr(x,"Type").EndsWith("/worksheet")&&Attr(x,"TargetMode")!="External").ToDictionary(x=>Attr(x,"Id"),x=>Attr(x,"Target"));
    var result=new List<Page>();
    foreach(var sheet in book.Descendants(ns+"sheet")){
     string id=sheet.Attributes().Where(a=>a.Name.LocalName=="id").Select(a=>a.Value).FirstOrDefault();
     if(Attr(sheet,"state","visible")!="visible"||id==null||!links.ContainsKey(id))continue;
     string path=links[id].TrimStart('/');
     if(path.StartsWith("worksheets/"))path="xl/"+path;
     if(path.StartsWith("xl/worksheets/")&&!path.Contains("..")&&z.GetEntry(path)!=null)result.Add(new Page{name=Attr(sheet,"name"),part=path});
    }
    if(result.Any(p=>String.IsNullOrWhiteSpace(p.name))||result.GroupBy(p=>p.name,StringComparer.OrdinalIgnoreCase).Any(g=>g.Count()>1))throw new InvalidDataException();
    if(result.Count==0)throw new Exception("В файле нет видимых обычных листов.");return result.ToArray();
   }
  }
  class Style {public string css="",fmt="";public bool date,percent,time;}
  static string ColorOf(XElement x){
   string c=Attr(x,"rgb");return Regex.IsMatch(c,"^(?:[a-fA-F0-9]{2})?[a-fA-F0-9]{6}$")?"#"+c.Substring(c.Length-6):"";
  }
  static Style[] Styles(ZipArchive z){
   var d=Read(z,"xl/styles.xml",true);if(d==null)return new[]{new Style()};
   XNamespace n=d.Root.Name.Namespace;
   Func<string,XElement[]> list=k=>d.Root.Element(n+k)==null?new XElement[0]:d.Root.Element(n+k).Elements().ToArray();
   var fonts=list("fonts");var fills=list("fills");var formats=list("numFmts").ToDictionary(f=>Num(Attr(f,"numFmtId")),f=>Attr(f,"formatCode"));
   return list("cellXfs").Select(x=>{
    var s=new Style();int id=Num(Attr(x,"numFmtId"));string fmt="";
    if(formats.ContainsKey(id))fmt=formats[id].ToLowerInvariant();
    string raw=Regex.Replace(fmt,"\"[^\"]*\"|\\[[^\\]]*\\]|\\\\.","");
    s.percent=id==9||id==10||raw.Contains("%");s.date=id>=14&&id<=17||id==22||Regex.IsMatch(raw,"[ydдг]");s.time=id>=18&&id<=22||id>=45&&id<=47||raw.Contains("h");
    if(s.date)s.fmt=s.time?"yyyy-mm-dd hh:mm":"yyyy-mm-dd";else if(s.time)s.fmt="hh:mm:ss";else if(s.percent)s.fmt="0.00%";else if(id==2||id==4)s.fmt="0.00";
    var font=fonts.ElementAtOrDefault(Num(Attr(x,"fontId")));var fill=fills.ElementAtOrDefault(Num(Attr(x,"fillId")));
    if(font!=null){
     if(font.Element(n+"b")!=null&&Attr(font.Element(n+"b"),"val")!="0")s.css+="font-weight:bold;";
     if(font.Element(n+"i")!=null)s.css+="font-style:italic;";
     var col=ColorOf(font.Element(n+"color"));if(col!="")s.css+="color:"+col+";";
     double size;if(double.TryParse(Attr(font.Element(n+"sz"),"val"),NumberStyles.Float,inv,out size)&&size>=6&&size<=64)s.css+="font-size:"+size.ToString(inv)+"pt;";
    }
    if(fill!=null){var bg=ColorOf(fill.Descendants(n+"fgColor").FirstOrDefault());if(bg!="")s.css+="background-color:"+bg+";";}
    var align=Attr(x.Element(n+"alignment"),"horizontal");if(align=="center"||align=="left"||align=="right")s.css+="text-align:"+align+";";
    if(Attr(x.Element(n+"alignment"),"wrapText")=="1")s.css+="white-space:pre-wrap;";
    return s;
   }).ToArray();
  }
  internal static string Rich(XElement x,XNamespace ns){
   if(x==null)return "";return String.Concat(x.Elements().Where(a=>a.Name==ns+"t"||a.Name==ns+"r").Select(a=>a.Name==ns+"t"?a.Value:String.Concat(a.Elements(ns+"t").Select(q=>q.Value))));
  }
  internal static string Column(int c){string v="";while(c>0){c--;v=(char)('A'+c%26)+v;c/=26;}return v;}
  internal static int Col(string a){
   int v=0;foreach(char ch in a){if(ch<'A'||ch>'Z')break;v=checked(v*26+ch-'A'+1);}return v;
  }
  static string Quoted(string s){return s.IndexOfAny(new[]{'\t','\n','\r','"'})<0?s:"\""+s.Replace("\"","\"\"")+"\"";}
  internal static Packet Load(string file,Page page,bool styled,Formulas rules=null){
   using(var z=Open(file)){
    var metadata=Read(z,"xl/workbook.xml");bool epoch=new[]{"1","true"}.Contains(Attr(metadata.Root.Elements().FirstOrDefault(e=>e.Name.LocalName=="workbookPr"),"date1904"));
    var sheet=Read(z,page.part);XNamespace n=sheet.Root.Name.Namespace;
    var strings=Read(z,"xl/sharedStrings.xml",true);var shared=strings==null?new string[0]:strings.Root.Elements(strings.Root.Name.Namespace+"si").Select(x=>Rich(x,x.Name.Namespace)).ToArray();
    var styles=Styles(z);var p=new Packet();var cells=new Dictionary<long,XElement>();
    var rows=sheet.Root.Element(n+"sheetData");
    if(rows==null)throw new Exception("Нет данных на листе.");
    p.hidden=sheet.Descendants(n+"col").Any(x=>Attr(x,"hidden")=="1");int r=0;
    foreach(var row in rows.Elements(n+"row")){
     r=Num(Attr(row,"r"),r+1);int c=0;
     if(Attr(row,"hidden")=="1")p.hidden=true;
     foreach(var cell in row.Elements(n+"c")){
      string address=Attr(cell,"r");c=address==""?c+1:Col(address);
      if(r<1||c<1||c>16384||r>1048576)throw new Exception("Некорректный адрес ячейки.");
      if(cell.Element(n+"f")!=null){
       p.formulas++;if(cell.Element(n+"v")==null||cell.Element(n+"v").Value==""&&Attr(cell,"t")!="str")throw new Exception("У формулы "+address+" нет сохранённого результата. Пересчитайте и сохраните книгу в Excel.");
      }
      if(cell.Element(n+"v")==null&&cell.Element(n+"is")==null)continue;
      cells[((long)r<<20)+c]=cell;p.rows=Math.Max(p.rows,r);p.cols=Math.Max(p.cols,c);
      if((long)p.rows*p.cols>250000)throw new Exception("Быстрый перенос ограничен 250 000 ячеек от A1. Для большого листа используйте «Импорт XLSX» из Excel.");
     }
    }
    if(cells.Count==0&&rules!=null){p.rows=p.cols=1;}else if(cells.Count==0)throw new Exception("Лист пуст. Выберите другой лист.");
    p.nonEmpty=cells.Count;
    var html=new StringBuilder("<table id=\"sb-"+p.marker+"\" style=\"border-collapse:collapse\"><tbody>");var plain=new StringBuilder();
    for(r=1;r<=p.rows;r++){
     html.Append("<tr>");if(r>1)plain.Append("\r\n");
     for(int c=1;c<=p.cols;c++){
      if(c>1)plain.Append('\t');XElement cell;
      if(!cells.TryGetValue(((long)r<<20)+c,out cell)){html.Append("<td></td>");continue;}
      string type=Attr(cell,"t","n"),v=(string)cell.Element(n+"v")??"";
      Style style=styles.ElementAtOrDefault(Num(Attr(cell,"s")))??new Style();
      if(type=="s"){int idx=Num(v,-1);if(idx<0||idx>=shared.Length)throw new Exception("Не найдена строка XLSX.");v=shared[idx];}
      if(type=="inlineStr")v=Rich(cell.Element(n+"is"),n);
      string display=v,raw,format="";double number;
      if(type=="n"&&Double.TryParse(v,NumberStyles.Float,inv,out number)&&!Double.IsNaN(number)&&!Double.IsInfinity(number)){
       if(epoch&&style.date)number+=1462;
       display=number.ToString("G15",ru);
       if((style.date||style.time)&&number>=0&&number<2958465)display=DateTime.FromOADate(number).ToString(style.date?(style.time?"dd.MM.yyyy HH:mm":"dd.MM.yyyy"):"HH:mm:ss",ru);
       else if(style.percent)display=(number*100).ToString("0.########",ru)+"%";
       raw="{\"1\":3,\"3\":"+number.ToString("R",inv)+"}";
       if(style.fmt!="")format=" data-sheets-numberformat='"+Enc("{\"1\":"+(style.date?style.time?5:2:style.time?3:style.percent?4:1)+",\"2\":\""+style.fmt+"\",\"3\":1}")+"'";
      }else if(type=="b"){display=v=="1"?"TRUE":"FALSE";raw="{\"1\":4,\"4\":"+(v=="1"?"true":"false")+"}";}
      else{
       raw="{\"1\":2,\"2\":"+Wire.Json(display)+"}";
       if(Regex.IsMatch(display,@"^\s*[=+@-]"))display="'"+display;
      }
      if(display.Length>50000)throw new Exception("В ячейке больше 50 000 символов.");
      if(r<=4&&c<=5)p.sample[r-1,c-1]=display;
      plain.Append(Quoted(display));
      html.Append("<td data-sheets-value='").Append(Enc(raw)).Append("'").Append(format);
      if(rules!=null){string expr=rules.ConvertCell(cell,r,c);if(expr!=null)html.Append(" data-sheets-formula='").Append(Enc(expr)).Append("'");}
      if(styled&&style.css!="")html.Append(" style=\"").Append(style.css).Append("\"");
      html.Append(">").Append(Enc(display).Replace("\r","").Replace("\n","<br>")).Append("</td>");
      if(html.Length>28000000)throw new Exception("Слишком большой объём данных для буфера обмена. Используйте импорт XLSX.");
     }
     html.Append("</tr>");
    }
    p.plain=plain.ToString();p.html=html.Append("</tbody></table>").ToString();return p;
   }
  }
 }
}

