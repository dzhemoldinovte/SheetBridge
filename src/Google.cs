using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Net.Sockets;
using System.Text;
using System.Web;
using System.Collections.Generic;
using System.Linq;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
namespace SheetBridge {
 using Map=Dictionary<string,object>;
 internal static class Auth{
  static string client=Path.Combine(Wire.Home,"desktop.json"),token=Path.Combine(Wire.Home,"account.bin");
  internal static bool Ready{get{return File.Exists(client);}}
  internal static void Forget(){if(File.Exists(token))File.Delete(token);}
  static Map Parse(string json){
   var d=Wire.Read<Map>(json);
   if(d==null||!d.ContainsKey("installed"))throw new Exception("Нужен JSON клиента OAuth типа «Приложение для компьютеров».");
   var c=(Map)d["installed"];
   if(!c.ContainsKey("client_id")||!((string)c["client_id"]).EndsWith(".apps.googleusercontent.com")||!c.ContainsKey("client_secret")) throw new Exception("Проверьте файл клиента Google.");
   return c;
  }
  internal static void Set(string file){string s=File.ReadAllText(file);Parse(s);Directory.CreateDirectory(Wire.Home);Forget();File.WriteAllText(client,s);}
  static string Url64(byte[] b){return Convert.ToBase64String(b).TrimEnd('=').Replace('+','-').Replace('/','_');}
  static string RandomText(){var b=new byte[32];using(var r=RandomNumberGenerator.Create())r.GetBytes(b);return Url64(b);}
  static string Form(Map m){return String.Join("&",m.Select(k=>k.Key+"="+Uri.EscapeDataString((string)k.Value)));}
  static Map GetTokens(Map data){
   using(var h=new HttpClient(new HttpClientHandler{AllowAutoRedirect=false,SslProtocols=System.Security.Authentication.SslProtocols.Tls12})){
    var r=h.PostAsync("https://oauth2.googleapis.com/token",new StringContent(Form(data), Encoding.UTF8,"application/x-www-form-urlencoded")).GetAwaiter().GetResult();
    var res=Wire.Read<Map>(r.Content.ReadAsStringAsync().GetAwaiter().GetResult());
    if(!r.IsSuccessStatusCode){
     if(res.ContainsKey("error") && (string)res["error"]=="invalid_grant" && data.ContainsKey("refresh_token")){Forget();return null;}
     throw new Exception("Google не подтвердил вход. Проверьте настройки OAuth и список тестовых пользователей.");
    }return res;
   }
  }
  internal static string Access(){
   if(!Ready)throw new Exception("Выберите JSON в настройках или воспользуйтесь импортом XLSX.");
   var c=Parse(File.ReadAllText(client));var data=new Map{{"client_id",c["client_id"]},{"client_secret",c["client_secret"]}};
   if(File.Exists(token)){
    try{
     var refresh=Encoding.UTF8.GetString(ProtectedData.Unprotect(File.ReadAllBytes(token),null,DataProtectionScope.CurrentUser));
     var fields=new Map(data){{"grant_type","refresh_token"},{"refresh_token",refresh}};
     var t=GetTokens(fields);if(t!=null)return (string)t["access_token"];
    }catch(CryptographicException){Forget();}
   }
   var listener=new TcpListener(IPAddress.Loopback,0);listener.Start();
   try{
    string url="http://127.0.0.1:"+((IPEndPoint)listener.LocalEndpoint).Port+"/",state=RandomText(),verifier=RandomText();
    string challenge;using(var sha=SHA256.Create())challenge=Url64(sha.ComputeHash(Encoding.ASCII.GetBytes(verifier)));
    var q=new Map{{"client_id",c["client_id"]},{"redirect_uri",url},{"response_type","code"},{"scope","https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.file"},{"access_type","offline"},{"prompt","consent select_account"},{"state",state},{"code_challenge",challenge},{"code_challenge_method","S256"}};
    Process.Start("https://accounts.google.com/o/oauth2/v2/auth?"+Form(q));
    var timer=Stopwatch.StartNew();
    while(timer.Elapsed.TotalSeconds<180){
     if(!listener.Pending()){System.Threading.Thread.Sleep(120);continue;}
     using(var tcp=listener.AcceptTcpClient()){
      tcp.ReceiveTimeout=3000;
      var stream=tcp.GetStream(); var line=new StreamReader(stream).ReadLine();
      if(line==null||!line.StartsWith("GET /?"))continue;
      var args=HttpUtility.ParseQueryString(line.Split(' ')[1].Substring(2));
      if(args["state"]!=state)continue;
      string msg=String.IsNullOrEmpty(args["code"])?"Вход отменён.":"Вернитесь в Excel. Эту вкладку можно закрыть.";
      var bytes=Encoding.UTF8.GetBytes("HTTP/1.1 200 OK\r\nContent-Type: text/plain; charset=utf-8\r\nCache-Control: no-store\r\nConnection: close\r\n\r\n"+msg);
      stream.Write(bytes,0,bytes.Length);
      if(String.IsNullOrEmpty(args["code"]))throw new Exception(msg);
      data["redirect_uri"]=url;data["grant_type"]="authorization_code";data["code"]=args["code"];data["code_verifier"]=verifier;
      var t=GetTokens(data);
      if(t.ContainsKey("refresh_token"))File.WriteAllBytes(token,ProtectedData.Protect(Encoding.UTF8.GetBytes((string)t["refresh_token"]),null,DataProtectionScope.CurrentUser));
      return (string)t["access_token"];
     }
    }throw new Exception("Время ожидания входа истекло.");
   }finally{listener.Stop();}
  }
 }
 internal class Job{
  internal Tab target;
  internal string name,file,warning="",newGid="",stage="",finalName="",destination="";
  internal int position;
  internal bool verified,started;
 }
 internal sealed class Google:IDisposable{
  const string Sheets="https://sheets.googleapis.com/v4/spreadsheets/",Drive="https://www.googleapis.com/drive/v3/files/";
  readonly HttpClient http;
  internal Google(string access,HttpMessageHandler mock=null){
   http=new HttpClient(mock??new HttpClientHandler{AllowAutoRedirect=false,SslProtocols=System.Security.Authentication.SslProtocols.Tls12}){Timeout=TimeSpan.FromSeconds(110)};
   http.DefaultRequestHeaders.Authorization=new AuthenticationHeaderValue("Bearer",access);
  }
  public void Dispose(){http.Dispose();}
  static HttpContent Json(object data){return new StringContent(Wire.Json(data),Encoding.UTF8,"application/json");}
  Map Call(string method,string url,object data=null){
   using(var req=new HttpRequestMessage(new HttpMethod(method),url)){
    if(data!=null)req.Content=data as HttpContent??Json(data);
    using(var resp=http.SendAsync(req).GetAwaiter().GetResult()){
     string body=resp.Content.ReadAsStringAsync().GetAwaiter().GetResult();
     if(!resp.IsSuccessStatusCode){
      string detail="";
      try{detail=(string)((Map)Wire.Read<Map>(body)["error"])["message"];}catch{}
      throw new Exception("Google, код "+(int)resp.StatusCode+". "+detail);
     }return String.IsNullOrEmpty(body)?new Map():Wire.Read<Map>(body);
    }
   }
  }
  Map Info(string id){return Call("GET",Sheets+id+"?fields=properties(title),sheets(properties(sheetId,title,index,gridProperties(rowCount,columnCount)))");}
  static List<Map> Tabs(Map data){return ((System.Collections.IEnumerable)data["sheets"]).Cast<object>().Select(x=>(Map)((Map)x)["properties"]).OrderBy(p=>Convert.ToInt32(p["index"])).ToList();}
  internal static string Unique(string name,IEnumerable<string> names){
   var set=new HashSet<string>(names,StringComparer.OrdinalIgnoreCase);
   string s=name;for(int n=2;set.Contains(s);n++)s=name+" ("+n+")";return s;
  }
  internal void Inspect(Job j){
   var meta=Info(j.target.book);
   j.destination=(string)((Map)meta["properties"])["title"];
   var tabs=Tabs(meta);
   j.finalName=Unique(j.name,tabs.Select(x=>(string)x["title"]));
   if(j.position==1&&!tabs.Any(x=>x["sheetId"].ToString()==j.target.gid))throw new Exception("В ссылке нет действующего номера листа. Выберите размещение в конце или в начале.");
  }
  internal void Transfer(Job j){
   string temp=null;
   try{
    j.stage="Конвертация XLSX на Google Диске";
    if(new FileInfo(j.file).Length>5*1024*1024)throw new Exception("Для XLSX больше 5 МБ используйте импорт через браузер.");
    var parts=new MultipartContent("related","bridge_"+Guid.NewGuid().ToString("N"));
    parts.Add(Json(new{name="SheetBridge "+Guid.NewGuid().ToString("N"),mimeType="application/vnd.google-apps.spreadsheet"}));
    var data=new ByteArrayContent(File.ReadAllBytes(j.file));data.Headers.ContentType=new MediaTypeHeaderValue("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");parts.Add(data);
    temp=(string)Call("POST","https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id",parts)["id"];
    if(!Regex.IsMatch(temp,"^[a-zA-Z0-9_-]+$")||temp==j.target.book){temp=null;throw new Exception("Не получен ID временного файла.");}
    var src=Tabs(Info(temp)).Single();
    j.stage="Добавление нового листа";j.started=true;
    var copy=Call("POST",Sheets+temp+"/sheets/"+src["sheetId"]+":copyTo",new{destinationSpreadsheetId=j.target.book});
    j.newGid=copy["sheetId"].ToString();
    var list=Tabs(Info(j.target.book));
    var copied=list.Single(x=>x["sheetId"].ToString()==j.newGid);
    var others=list.Where(x=>x!=copied).ToList();
    j.finalName=Unique(j.name,others.Select(x=>(string)x["title"]));
    int pos=others.Count;
    if(j.position==2)pos=0;
    if(j.position==1){
     int i=others.FindIndex(x=>x["sheetId"].ToString()==j.target.gid);
     if(i<0)throw new Exception("Опорный лист уже закрыт или удалён.");pos=i+1;
    }
    int index=pos>(int)copied["index"]?pos+1:pos;
    j.stage="Название и порядок листов";
    Call("POST",Sheets+j.target.book+":batchUpdate",new{requests=new[]{new{updateSheetProperties=new{properties=new{sheetId=copy["sheetId"],title=j.finalName,index=index},fields="title,index"}}}});
    j.stage="Проверка результата";
    var result=Tabs(Info(j.target.book)).Single(x=>x["sheetId"].ToString()==j.newGid);
    if((string)result["title"]!=j.finalName||(int)result["index"]!=pos)throw new Exception("Проверьте название и положение вкладки.");
    foreach(string field in new[]{"rowCount","columnCount"})if(!Equals(((Map)src["gridProperties"])[field],((Map)result["gridProperties"])[field]))throw new Exception("Размеры сетки после копирования различаются.");
    j.verified=true;
   }finally{
    if(temp!=null)try{Call("DELETE",Drive+temp);}catch{j.warning="Не удалось удалить временный файл на Диске. Проверьте https://docs.google.com/spreadsheets/d/"+temp+"/edit";}
   }
  }
 }
}
