using System;
using System.Collections.Generic;
using System.Text;
using System.Linq;
using System.Xml.Linq;
using System.Text.RegularExpressions;
using System.Globalization;
namespace SheetBridge {
 internal sealed class Formulas {
  internal int live, fixedCount, sourceErrors, linked;
  internal Dictionary<string,string> names;
  internal readonly HashSet<string> references=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
  internal bool r1;
  internal string page;
  internal Formulas(Dictionary<string,string> map,string sheet,bool relative){names=map;page=sheet;r1=relative;}
  static readonly HashSet<string> allowed=new HashSet<string>(("IF IFERROR IFNA IFS SWITCH AND OR NOT XOR TRUE FALSE ABS INT MOD ROUND ROUNDUP ROUNDDOWN MROUND CEILING FLOOR SIGN TRUNC POWER SQRT EXP LOG LN PI RAND RANDBETWEEN SUM SUMSQ PRODUCT SUMPRODUCT AVERAGE AVERAGEA MEDIAN MIN MAX MAXIFS MINIFS SMALL LARGE COUNT COUNTA COUNTBLANK SUMIF SUMIFS AVERAGEIF AVERAGEIFS COUNTIF COUNTIFS SUBTOTAL STDEV STDEV.S STDEV.P STDEVP VAR VAR.S VAR.P RANK RANK.EQ PERCENTILE QUARTILE CORREL SLOPE VLOOKUP HLOOKUP XLOOKUP LOOKUP MATCH INDEX CHOOSE ROW COLUMN ROWS COLUMNS OFFSET ADDRESS ISNUMBER ISTEXT ISBLANK ISERROR ISERR ISNA ISLOGICAL ISEVEN ISODD N NA LEFT RIGHT MID LEN TRIM LOWER UPPER PROPER CLEAN CONCATENATE TEXTJOIN TEXT VALUE SUBSTITUTE REPLACE FIND SEARCH EXACT CHAR CODE T DATE TIME DATEVALUE TIMEVALUE YEAR MONTH DAY WEEKDAY WEEKNUM ISOWEEKNUM EDATE EOMONTH HOUR MINUTE SECOND DAYS DATEDIF DAYS360 YEARFRAC NETWORKDAYS WORKDAY TODAY NOW PMT PV FV NPER RATE IPMT PPMT IRR NPV XIRR XNPV SIN COS TAN LOG10 ROUND EVEN ODD SUMX2MY2 SUMX2PY2").Split(' '),StringComparer.OrdinalIgnoreCase);
  static Regex token=new Regex(@"\G(?:""(?:""""|[^""])*""|(?<fx>[\w.]+)(?=\s*\()|(?:(?<sh>'(?:[^']|'')+'|[\w.]+)!)?(?:(?<a>\$?[A-Za-z]{1,3}\$?[1-9]\d*)(?::(?<b>\$?[A-Za-z]{1,3}\$?[1-9]\d*))?|(?<c>\$?[A-Za-z]{1,3}):(?<d>\$?[A-Za-z]{1,3})|(?<e>\$?\d+):(?<g>\$?\d+))(?![\w.!])|(?<bool>TRUE|FALSE)(?![\w])|(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?|[\s()+*/^%,=<>:&-])",RegexOptions.Compiled|RegexOptions.IgnoreCase|RegexOptions.CultureInvariant);
  static Regex address=new Regex(@"^(\$?)([A-Za-z]*)(\$?)(\d*)$",RegexOptions.Compiled);
  static string Ref(string text,int row,int col,int dr,int dc,bool relative){
   Match x=address.Match(text);
   string a=x.Groups[2].Value.ToUpperInvariant(),b=x.Groups[4].Value;
   bool ca=x.Groups[1].Value!=""&&a!="",ra=a==""?x.Groups[1].Value!="":x.Groups[3].Value!="";
   int c=0;foreach(char ch in a)c=c*26+ch-'A'+1;
   int r=b==""?0:Int32.Parse(b);
   if(a!=""&&!ca)c+=dc;if(b!=""&&!ra)r+=dr;
   if(a!=""&&(c<1||c>16384)||b!=""&&(r<1||r>1048576))throw new FormatException();
   if(!relative)return (a==""?"":(ca?"$":"")+Workbook.Column(c))+(b==""?"":(ra?"$":"")+r);
   return (b==""?"":"R"+(ra?r.ToString():r==row?"":"["+(r-row)+"]"))+(a==""?"":"C"+(ca?c.ToString():c==col?"":"["+(c-col)+"]"));
  }
  class Basis{public int row,col;public string text;}
  Dictionary<string,Basis> shared=new Dictionary<string,Basis>();
  internal string ConvertCell(XElement cell,int row,int col){
   var ns=cell.Name.Namespace;var f=cell.Element(ns+"f");
   var type=(string)cell.Attribute("t")??"n";
   if(type=="e")sourceErrors++;
   if(f==null)return null;
   string ft=(string)f.Attribute("t")??"normal",si=(string)f.Attribute("si");
   string s=f.Value;int dr=0,dc=0;
   if(ft=="shared"&&si!=null){
    if(s.Length>0)shared[si]=new Basis{row=row,col=col,text=s};
    else if(shared.ContainsKey(si)){var h=shared[si];s=h.text;dr=row-h.row;dc=col-h.col;}
   }
   fixedCount++;
   if(type=="e"||ft!="normal"&&ft!="shared"||s==""||s.Length>8192)return null;
   string cache=(string)cell.Element(ns+"v");
   if(cache==null)throw new Exception("Нет результата "+page+"!"+(string)cell.Attribute("r")+". Пересчитайте книгу в Excel.");
   bool cross=false;
   List<string> used=null;
   var sb=new StringBuilder();int at=0;
   try{
    while(at<s.Length){
     var m=token.Match(s,at);if(!m.Success||m.Index!=at)return null;
     at+=m.Length;
     if(m.Groups["fx"].Success){
      string fx=Regex.Replace(m.Value,@"^_xlfn\.(_xlws\.)?","",RegexOptions.IgnoreCase);
      if(!allowed.Contains(fx))return null;
      sb.Append(fx.ToUpperInvariant());continue;
     }
     if(m.Groups["sh"].Success){
      string name=m.Groups["sh"].Value;
      if(name.StartsWith("'"))name=name.Substring(1,name.Length-2).Replace("''","'");
      string actual;if(!names.TryGetValue(name,out actual))return null;
      if(!String.Equals(page,name,StringComparison.OrdinalIgnoreCase)){
       cross=true;
       if(used==null)used=new List<string>();
       used.Add(actual);
      }
      sb.Append("'").Append(actual.Replace("'","''")).Append("'!");
     }
     if(m.Groups["a"].Success||m.Groups["c"].Success||m.Groups["e"].Success){
      var pair=m.Groups["a"].Success?"ab":m.Groups["c"].Success?"cd":"eg";
      string first=m.Groups[pair[0].ToString()].Value,second=m.Groups[pair[1].ToString()].Value;
      sb.Append(Ref(first,row,col,dr,dc,r1));
      if(second!="")sb.Append(':').Append(Ref(second,row,col,dr,dc,r1));
     }else sb.Append(m.Value);
    }
   }catch(FormatException){return null;}catch(OverflowException){return null;}
   string fallback;
   if(type=="str"||cache=="")fallback="\""+cache.Replace("\"","\"\"")+"\"";
   else if(type=="b")fallback=cache=="1"?"TRUE":"FALSE";
   else if(type=="n"&&Regex.IsMatch(cache,@"^-?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$"))fallback=cache;
   else return null;
   if(fallback.Length>255||sb.Length+fallback.Length>8100)return null;
   fixedCount--;live++;if(cross){linked++;references.UnionWith(used);}
   return (r1?"=":"")+"IFERROR("+sb+","+fallback+")";
  }
 }
}
