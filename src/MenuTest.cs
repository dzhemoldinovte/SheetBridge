using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
namespace SheetBridge {
 internal sealed class TestControls {
  internal List<TestControl> items=new List<TestControl>();
  public int Count{get{return items.Count;}}
  public TestControl this[int i]{get{return items[i-1];}}
  public TestControl Add(int kind,object id,object par,object index,bool temporary){
   if(!temporary)throw new Exception("Excel command is not temporary");
   var button=new TestControl{parent=this,kind=kind};
   items.Insert(index is int ? (int)index-1 : items.Count,button);return button;
  }
 }
 internal sealed class TestControl {
  public string Caption{get;set;}public string Tag{get;set;}public bool Enabled{get;set;}public bool BeginGroup{get;set;}
  public Action Fire{get;set;}
  public TestControls Controls=new TestControls();
  internal TestControls parent;internal int kind;
  public void Delete(bool temporary){parent.items.Remove(this);}
 }
 internal sealed class TestExcel {
  public object StatusBar{get;set;}
  public Dictionary<string,TestControl> CommandBars=new Dictionary<string,TestControl>{{"Ply",new TestControl()}};
 }
 internal static class MenuTest {
  static void Assert(bool b,string msg){if(!b)throw new Exception(msg);Console.WriteLine("OK "+msg);}
  internal static void Run(){
   var first=new Tab{pid=9,tab=6,book="abc1234567",title="Аналитика & <Ростов>",active=true};
   var other=new Tab{pid=9,tab=7,book="abc7654321",title="Аналитика & <Ростов>"};
   var duplicate=new Tab{pid=9,tab=8,book="abc1234567",title="Та же книга"};
   var list=TargetAction.Unique(new[]{first,other,duplicate});
   Assert(list.Length==2&&list[0]==first,"deduplicate by file ID, retain different IDs with equal titles");
   Assert(!TargetAction.Matches(first,other)&&!TargetAction.Matches(first,duplicate)&&TargetAction.Matches(first,first),"target identity before copy");
   var x=new TestExcel();var ply=x.CommandBars["Ply"].Controls;
   ply.Add(1,null,null,1,true).Caption="Excel built-in";
   ply.Add(10,null,null,1,true).Tag="SheetBridge.V3.app.copy";
   ply.Add(10,null,null,1,true).Tag="SheetBridge.V3.app.move";
   Assert(SheetWindows.Clean("1: Тест - Google Таблицы, профиль Работа — Яндекс Браузер")=="Тест","Yandex title, profile and window number");
   Assert(SheetWindows.Clean("Google Диск — Яндекс Браузер")==""&&SheetWindows.Clean("Отчёт - Google Sheets - Google Chrome")=="Отчёт","only spreadsheet browser windows");
   using(var menu=new ExcelMenu(x,true)){
    x.StatusBar=false;
    menu.ShowStatus("Загрузка…");
    Assert(((string)x.StatusBar).Contains("Загрузка"),"progress on Excel status bar");
    menu.ShowStatus("Готово",5);menu.ClearStatus();
    Assert(Object.Equals(x.StatusBar,false),"Excel controls the status bar after a transfer");
    x.StatusBar="Other";
    menu.ShowStatus("Загрузка…");menu.ClearStatus();
    Assert((string)x.StatusBar=="Other","restore another add-in's initial status");
    menu.ShowStatus("Работаю…");x.StatusBar="Changed";menu.ClearStatus();
    Assert((string)x.StatusBar=="Changed","do not clear unrelated status");
    menu.Rebuild(list);
    Assert(ply.Count==4&&ply[1].kind==10&&ply[2].kind==10&&ExcelMenu.Present(x),"native popup menus mounted");
    Assert(ply[1].Caption.StartsWith("Копировать")&&ply[2].Caption.StartsWith("Переместить"),"copy and move are separate");
    Assert(ply[1].Controls[1].Caption.Contains("&&")&&ply[1].Controls[1].Caption.Contains("1234567")&&ply[1].Controls[2].Caption.Contains("7654321"),"caption escaping and ID suffixes");
    Assert(ply[1].Controls[1].Tag.Contains("copy_9_6_")&&ply[2].Controls[1].Tag.Contains("move_9_6_"),"actions bound to the target tab");
    Assert(ply[3].Caption=="Копировать из Google Таблиц"&&ply[3].Controls[1].Tag.Contains("import_9_6_"),"import from the selected open Google tab");
    var xml=XElement.Parse(menu.RibbonXml());
    Assert(xml.Descendants().Count(e=>(string)e.Attribute("onAction")=="SendTarget")==7,"ribbon targets and refresh action");
    var root=ply[1];
    using(var second=new ExcelMenu(x,false)){second.Rebuild(list);Assert(ply.Count==4&&!second.Mounted,"desktop does not duplicate installed commands");}
    menu.Rebuild(new[]{other});
    Assert(Object.ReferenceEquals(root,ply[1]),"stable root on refresh");
    Assert(ply.Count==4&&ply[1].Controls.Count==3&&ply[1].Controls[1].Caption.Contains("7654321"),"closed tab removed, no duplicate controls");
    menu.Rebuild(new Tab[0]);
    menu.ShowStatus("Загрузка…");
    Assert(ply[1].Controls[1].Enabled==false&&ply[1].Controls[2].Fire!=null,"empty list and reload");
   }
   Assert((string)x.StatusBar=="Changed","reset status on unload");
   Assert(ply.Count==1&&ply[1].Caption=="Excel built-in","preserve Excel built-ins on unload");
   var ok=new Reply{ok=true,created="Продажи"};
   Assert(!ExcelMenu.CanRemove(false,ok)&&!ExcelMenu.CanRemove(true,new Reply{ok=false,created="Лист 2",error="manual"})&&!ExcelMenu.CanRemove(true,new Reply{ok=true})&&ExcelMenu.CanRemove(true,ok),"deletion prompt only on positive move acknowledgement");
  }
 }
}
