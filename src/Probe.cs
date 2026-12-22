using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Xml.Linq;
using System.Text;
namespace SheetBridge {
 class Probe {
  static void Assert(bool b,string msg){if(!b)throw new Exception(msg);}
  static void Main(string[] args){
   Console.OutputEncoding=Encoding.UTF8;
   var pages=Workbook.Pages(args[0]);
   var map=Pack.Map(pages);
   var test=new Formulas(new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase){{"A","x"},{"B's","B's (2)"}}, "A",true);
   Func<string,string> check=s=>test.ConvertCell(new XElement("c",new XElement("f",s),new XElement("v","12")),2,2);
   Assert(check("SUM('B''s'!A$1:$C4,$B$2,A3)")=="=IFERROR(SUM('B''s (2)'!R1C[-1]:R[2]C3,R2C2,R[1]C[-1]),12)","refs");
   Assert(check("IF(A1=\"B!A1\",1,0)")!=null&&check("INDIRECT(\"A1\")")==null&&check("B!A2")==null&&check("WEBSERVICE(A1)")==null&&check("'[2]A'!A1")==null,"isolation");
   if(args[1]=="all"){
    var stats=Pack.Create(args[0],pages,args[2]);foreach(var s in stats)Console.WriteLine("{0}: {1} formulas / {2} linked / {3} constants / {4} source errors",s.page,s.live,s.linked,s.fixedCount,s.sourceErrors);
    Assert(Workbook.Pages(args[2]).Length==pages.Length,"output");return;
   }
   var subset=pages.Skip(1).ToArray();
   var part=Pack.Map(subset);
   foreach(var p in subset){
    var rules=new Formulas(part,p.name,true);
    var packet=Workbook.Load(args[0],p,true,rules);
    Console.WriteLine("{0} {1}x{2} HTML {3} live={4} linked={5} static={6} errors={7}",p.name,packet.rows,packet.cols,packet.html.Length,rules.live,rules.linked,rules.fixedCount,rules.sourceErrors);
    Assert(rules.live+rules.fixedCount==packet.formulas,"missing");
   }
   var selected=pages.Skip(3).Take(3).ToArray();
   Pack.Create(args[0],selected,args[2]);
   foreach(var p in selected){
    var rules=new Formulas(Pack.Map(selected),p.name,true);
    var packet=Workbook.Load(args[0],p,true,rules);
    Console.WriteLine("3-sheet pack: {0} live={1} linked={2} static={3}",p.name,rules.live,rules.linked,rules.fixedCount);
   }
  }
 }
}
