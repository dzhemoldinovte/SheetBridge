using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Net;
using System.Net.Http;
using System.Linq;
using System.Collections.Generic;
using System.Xml;
namespace SheetBridge{
 using Map=Dictionary<string,object>;
 class Fake:HttpMessageHandler{
  public string fail="";public bool deleted=false,created=false,renamed=false;public int pos=2;public string title;
  object Item(int id,string t,int i){return new{properties=new{sheetId=id,index=i,title=t,gridProperties=new{rowCount=500,columnCount=30}}};}
  protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage req,CancellationToken cancel){
   var path=req.RequestUri.AbsolutePath;
   object r;
   if(req.Headers.Authorization.Parameter!="test")throw new Exception("token");
   if(path=="/v4/spreadsheets/target"){
    var list=new List<object>{Item(0,"Продажи",0),Item(10,"Лист 2",1)};
    if(created)list.Add(Item(777,title,renamed&&fail=="order"?9:pos));
    r=new{properties=new{title="Дашборд"},sheets=list};
   }else if(path=="/upload/drive/v3/files"){
    if(!((MultipartContent)req.Content).Any(p=>p.Headers.ContentType.MediaType.Contains("spreadsheetml")))throw new Exception("no file");
    r=new{id="scratch"};
   }else if(path=="/v4/spreadsheets/scratch")r=new{sheets=new[]{Item(0,"Продажи",0)}};
   else if(path=="/v4/spreadsheets/scratch/sheets/0:copyTo"){
    if(fail=="copy")return new HttpResponseMessage(HttpStatusCode.Forbidden){Content=new StringContent("{}")};
    created=true;title="Копия";r=new{sheetId=777};
   }else if(path=="/v4/spreadsheets/target:batchUpdate"){
    var update=Wire.Read<Map>(await req.Content.ReadAsStringAsync());
    var items=((System.Collections.IEnumerable)update["requests"]).Cast<object>();var props=(Map)((Map)((Map)items.Single())["updateSheetProperties"])["properties"];
    if((int)props["sheetId"]!=777)throw new Exception("wrong gid");
    pos=(int)props["index"];title=(string)props["title"];renamed=true;r=new{};
   }else if(path=="/drive/v3/files/scratch"&&req.Method==HttpMethod.Delete){deleted=true;r=new{};}
   else throw new Exception(path);
   return new HttpResponseMessage(HttpStatusCode.OK){Content=new StringContent(Wire.Json(r))};
  }
 }
 public class MockBook{
  public string Name="Книга.xlsx",Path="C:\\Data";public bool ReadOnly=false,ProtectStructure=false,MultiUserEditing=false;
  public object[] Sheets=new object[]{new{Visible=-1},new{Visible=-1}};
 }
 public class MockSheet{
  public string Name="Продажи"; public MockBook Parent=new MockBook();
 }
 class Test{
  static void Check(bool b,string msg){if(!b)throw new Exception(msg);Console.WriteLine("OK "+msg);}
  [STAThread]public static void Main(string[] args){
   if(args.Length>0){
    var tabs=Wire.Tabs();Console.WriteLine(tabs.Length);
    Check(tabs.Length==1&&tabs[0].book=="target"&&tabs[0].title=="Дашборд"&&tabs[0].gid=="0","native messaging > memory > Excel");
    Check(Wire.Focus(tabs[0],"777"),"Excel > memory > native messaging");
    Check(Wire.Paste(tabs[0],new string('a',32),"Продажи").created=="Лист 2","application > paste > acknowledgement");
    return;
   }
   System.Windows.Forms.Application.EnableVisualStyles();
   
   new XmlDocument().LoadXml(new Connect().GetCustomUI(""));
   Check(Google.Unique("Тест",new[]{"тест","Тест (2)"})=="Тест (3)","duplicate name");
   bool invalid=false;try{Tab.Url("https://docs.google.com.invalid/spreadsheets/d/id/edit");}catch{invalid=true;}
   Check(invalid,"URL host validation");
   foreach(string fail in new[]{"","copy","order"})foreach(int pos in new[]{0,1,2}){
    var job=new Job{name="Продажи",position=pos,file="Browser/manifest.json",target=Tab.Url("https://docs.google.com/spreadsheets/u/0/d/target/edit#gid=0")};
    var fake=new Fake{fail=fail};
    using(var g=new Google("test",fake)){
     g.Inspect(job);
     bool threw=false;
     try{g.Transfer(job);}catch(Exception e){if(fail=="")throw;Console.WriteLine(e.Message);threw=true;}
     Check(threw==(fail!="") && fake.deleted && job.verified==(fail=="") && (fail!=""||(fake.title=="Продажи (2)"&&fake.pos==new[]{2,1,0}[pos])), "Google mock pos="+pos+" failure="+fail);
    }
   }
   MenuTest.Run();WorkbookTest.Run();var sheet=new MockSheet();
   Check(Exporter.Movable(sheet),"move allowed");
   sheet.Parent.Sheets=new object[]{new{Visible=-1}};
   Check(!Exporter.Movable(sheet),"last visible protected");
   sheet.Parent=new MockBook();using(var form=new TransferDialog(null,sheet)){
    Check(form.Controls.Count>=15,"dialog created");
    var combo=form.Controls.OfType<System.Windows.Forms.ComboBox>().ToList();combo[0].SelectedIndex=0;combo[1].Items.Add(new Tab{active=true,title="Анализ продаж · Ростов",book="sample1234567"});combo[1].SelectedIndex=0;
    form.Opacity=0; form.ShowInTaskbar=false; form.Show();using(var bmp=new System.Drawing.Bitmap(form.Width,form.Height)){
     form.DrawToBitmap(bmp,new System.Drawing.Rectangle(0,0,bmp.Width,bmp.Height));bmp.Save("../dialog.png");
    }
   }
  }
 }
}
