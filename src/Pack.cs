using System;
using System.IO;
using System.Xml;
using System.Xml.Linq;
using System.Linq;
using System.Collections.Generic;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
namespace SheetBridge {
 internal static class Pack {
  const string NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const string REL="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const string PKG="http://schemas.openxmlformats.org/package/2006/relationships";
  const string CT="http://schemas.openxmlformats.org/package/2006/content-types";
  static XmlReader Reader(ZipArchiveEntry entry){return XmlReader.Create(entry.Open(),new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,CloseInput=true,MaxCharactersInDocument=2000000000});}
  static XmlWriter Writer(ZipArchive z,string path){return XmlWriter.Create(z.CreateEntry(path,CompressionLevel.Fastest).Open(),new XmlWriterSettings{Encoding=new UTF8Encoding(false),CloseOutput=true});}
  static void Write(ZipArchive z,string path,XElement x){using(var w=Writer(z,path))x.WriteTo(w);}
  static void Copy(ZipArchive src,ZipArchive dst,string part){using(var a=src.GetEntry(part).Open())using(var b=dst.CreateEntry(part).Open())a.CopyTo(b);}
  internal static Dictionary<string,string> Map(IEnumerable<Page> pages){return pages.ToDictionary(x=>x.name,x=>x.name,StringComparer.OrdinalIgnoreCase);}
  static bool LocalRule(string term){
   if(String.IsNullOrWhiteSpace(term))return false;
   if(Regex.IsMatch(term,@"^""(?:[^""]|"""")*""$"))return true;
   var n=(XNamespace)NS;
   var rule=new Formulas(new Dictionary<string,string>(),"",false);
   return rule.ConvertCell(new XElement(n+"c",new XElement(n+"f",term.TrimStart('=')),new XElement(n+"v","0")),1,1)!=null;
  }
  static XElement Layout(XElement e){
   XNamespace n=NS;
   e.Descendants(n+"extLst").Remove();
   e.DescendantsAndSelf().Attributes().Where(a=>a.Name.NamespaceName==REL||a.Name.LocalName=="uid").Remove();
   switch(e.Name.LocalName){
    case "sheetPr":
     e.Attributes().Where(a=>!a.IsNamespaceDeclaration).Remove();
     e.Elements().Where(x=>x.Name!=n+"tabColor"&&x.Name!=n+"outlinePr").Remove();
     break;
    case "sheetViews":
     e.Elements().Skip(1).Remove();
     foreach(var view in e.Elements(n+"sheetView")){
      view.SetAttributeValue("workbookViewId",0);
      view.SetAttributeValue("tabSelected",null);
      view.Elements(n+"selection").Remove();
      view.Elements(n+"pivotSelection").Remove();
     }
     break;
    case "conditionalFormatting":
    case "dataValidations":
     e.Elements().Where(rule=>rule.Descendants().Any(v=>
       (v.Name.LocalName.StartsWith("formula")&&!LocalRule(v.Value))||
       (v.Name.LocalName=="cfvo"&&(string)v.Attribute("type")=="formula"&&!LocalRule((string)v.Attribute("val"))))).Remove();
     if(!e.HasElements)return null;
     if(e.Name.LocalName=="dataValidations")e.SetAttributeValue("count",e.Elements(n+"dataValidation").Count());
     break;
   }
   return e;
  }
  internal static Formulas[] Create(string source,Page[] pages,string output,Dictionary<string,string> mapping=null,ReceiveBatch import=null){
   var map=mapping??Map(pages);
   var stats=pages.Select(p=>new Formulas(map,p.name,false)).ToArray();
   using(var src=Workbook.Open(source))using(var stream=new FileStream(output,FileMode.CreateNew,FileAccess.Write))using(var dst=new ZipArchive(stream,ZipArchiveMode.Create)){
    XNamespace n=NS,r=REL,k=PKG,t=CT;
    Func<string,string,string,XElement> link=(id,type,target)=>new XElement(k+"Relationship",new XAttribute("Id","rId"+id),new XAttribute("Type",REL+"/"+type),new XAttribute("Target",target));
    Func<string,string,XElement> mime=(path,type)=>new XElement(t+"Override",new XAttribute("PartName","/xl/"+path),new XAttribute("ContentType","application/vnd.openxmlformats-officedocument.spreadsheetml."+type+"+xml"));
    var types=new XElement(t+"Types",new XElement(t+"Default",new XAttribute("Extension","rels"),new XAttribute("ContentType","application/vnd.openxmlformats-package.relationships+xml")),new XElement(t+"Default",new XAttribute("Extension","xml"),new XAttribute("ContentType","application/xml")),mime("workbook.xml","sheet.main"));
    var rels=new XElement(k+"Relationships");var tabs=new XElement(n+"sheets");
    var metadata=Workbook.Read(src,"xl/workbook.xml");
    bool epoch=new[]{"1","true"}.Contains((string)(metadata.Root.Elements().FirstOrDefault(e=>e.Name.LocalName=="workbookPr")??new XElement("p")).Attribute("date1904"));
    var strings=Workbook.Read(src,"xl/sharedStrings.xml",true);
    var shared=strings==null?new XElement[0]:strings.Root.Elements(n+"si").ToArray();
    string[] text=shared.Select(si=>Workbook.Rich(si,si.Name.Namespace)).ToArray();
    if(src.GetEntry("xl/styles.xml")!=null){Copy(src,dst,"xl/styles.xml");rels.Add(link("Styles","styles","styles.xml"));types.Add(mime("styles.xml","styles"));}
    if(src.GetEntry("xl/theme/theme1.xml")!=null){
     Copy(src,dst,"xl/theme/theme1.xml");rels.Add(link("Theme","theme","theme/theme1.xml"));
     types.Add(new XElement(t+"Override",new XAttribute("PartName","/xl/theme/theme1.xml"),new XAttribute("ContentType","application/vnd.openxmlformats-officedocument.theme+xml")));
    }
    var keep=new HashSet<string>{"sheetPr","dimension","sheetViews","sheetFormatPr","cols","autoFilter","mergeCells","conditionalFormatting","dataValidations","printOptions","pageMargins","pageSetup","rowBreaks","colBreaks"};
    for(int i=0;i<pages.Length;i++){
     var sheet=pages[i];var formulas=stats[i];string id=(i+1).ToString(),path="worksheets/sheet"+id+".xml";
     rels.Add(link(id,"worksheet",path));types.Add(mime(path,"worksheet"));
     tabs.Add(new XElement(n+"sheet",new XAttribute("name",map[sheet.name]),new XAttribute("sheetId",id),new XAttribute(r+"id","rId"+id)));
     using(var rd=Reader(src.GetEntry(sheet.part)))using(var w=Writer(dst,"xl/"+path)){
      w.WriteStartElement("worksheet",NS);
      if(!rd.ReadToFollowing("worksheet",NS)||rd.NamespaceURI!=NS)throw new Exception("Сохраните как стандартную книгу XLSX.");
      bool data=false;int edge=0;
      while(rd.Read()){
       if(rd.NodeType!=XmlNodeType.Element||rd.Depth!=1||rd.NamespaceURI!=NS)continue;
       if(keep.Contains(rd.LocalName)){
        using(var sub=rd.ReadSubtree()){var element=Layout(XElement.Load(sub));if(element!=null){
         if(import!=null&&element.Name.LocalName=="cols")import.TrackColumns(i,element);
         // Sheets sizes its grid from real cells, ignoring trailing hidden column declarations.
         if(element.Name.LocalName=="cols")foreach(var col in element.Elements(n+"col")){
          int end=(int)col.Attribute("max");
          if(end>26&&end<=16384&&((bool?)col.Attribute("hidden")==true||((int?)col.Attribute("outlineLevel")??0)>0))edge=Math.Max(edge,end);
         }
         element.WriteTo(w);
        }}
        continue;
       }
       if(rd.LocalName!="sheetData")continue;
       data=true;w.WriteStartElement("sheetData",NS);
       if(!rd.IsEmptyElement)while(rd.Read()){
        if(rd.NodeType==XmlNodeType.EndElement&&rd.Depth==1)break;
        if(rd.NodeType!=XmlNodeType.Element||rd.LocalName!="row")continue;
        XElement row;using(var sub=rd.ReadSubtree())row=XElement.Load(sub,LoadOptions.PreserveWhitespace);
        int y=(int)row.Attribute("r");
        foreach(var cell in row.Elements(n+"c")){
         var f=cell.Element(n+"f");string a=(string)cell.Attribute("r");
         string type=(string)cell.Attribute("t");
         if(f!=null){
          var v=cell.Element(n+"v");
          if(v==null||v.Value==""&&type!="str")throw new Exception("Пересчитайте "+sheet.name+"!"+a+" в Excel перед переносом.");
          string expr=formulas.ConvertCell(cell,y,Workbook.Col(a));
          if(expr!=null&&import!=null&&import.Postpone(i,a,expr))expr=null;
          if(expr!=null){f.RemoveAttributes();f.Value=expr;}else{f.Remove();if(type=="str")type="inlineFromCache";}
         }else if(type=="e")formulas.sourceErrors++;
         if(type=="s"||type=="inlineFromCache"||type=="e"){
          var v=cell.Element(n+"v");string s=type=="s"?text[(int)v]:v.Value;
          v.Remove();cell.SetAttributeValue("t","inlineStr");
          if(type=="s"&&strings!=null&&shared[(int)v].Elements(n+"r").Any())
           cell.Add(new XElement(n+"is",shared[(int)v].Elements(n+"r")));
          else cell.Add(new XElement(n+"is",new XElement(n+"t",new XAttribute(XNamespace.Xml+"space","preserve"),s)));
         }
         cell.SetAttributeValue("cm",null);cell.SetAttributeValue("vm",null);cell.Elements(n+"extLst").Remove();
        }
        if(edge>0&&import==null){
         var last=row.Elements(n+"c").LastOrDefault();
         if(last==null||Workbook.Col((string)last.Attribute("r"))<edge){
          row.Add(new XElement(n+"c",new XAttribute("r",Workbook.Column(edge)+y),new XAttribute("s",0),new XAttribute("t","inlineStr"),new XElement(n+"is",new XElement(n+"t",""))));
          row.SetAttributeValue("spans",null);
         }
         edge=0;
        }
        row.WriteTo(w);
       }
       w.WriteEndElement();
      }
      if(!data)throw new Exception("Отсутствует sheetData.");
      w.WriteEndElement();
     }
    }
    Write(dst,"[Content_Types].xml",types);Write(dst,"_rels/.rels",new XElement(k+"Relationships",link("1","officeDocument","xl/workbook.xml")));
    Write(dst,"xl/_rels/workbook.xml.rels",rels);
    Write(dst,"xl/workbook.xml",new XElement(n+"workbook",new XAttribute(XNamespace.Xmlns+"r",r),new XElement(n+"workbookPr",new XAttribute("date1904",epoch?1:0)),tabs,new XElement(n+"calcPr",new XAttribute("fullCalcOnLoad",1))));
   }
   return stats;
  }
 }
}
