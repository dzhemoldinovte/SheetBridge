using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
namespace SheetBridge {
 // Visible foreground tabs are only hints. Never type, paste or delete based on a title.
 internal static class SheetWindows {
  delegate bool EnumProc(IntPtr w,IntPtr data);
  [DllImport("user32.dll")]static extern bool EnumWindows(EnumProc cb,IntPtr data);
  [DllImport("user32.dll")]static extern bool IsWindowVisible(IntPtr hwnd);
  [DllImport("user32.dll",CharSet=CharSet.Unicode)]static extern int GetWindowText(IntPtr hwnd,StringBuilder t,int length);
  [DllImport("user32.dll")]static extern uint GetWindowThreadProcessId(IntPtr hwnd,out uint pid);
  [DllImport("user32.dll")]static extern bool SetForegroundWindow(IntPtr hwnd);
  [DllImport("user32.dll")]static extern bool IsIconic(IntPtr hwnd);
  [DllImport("user32.dll")]static extern bool ShowWindowAsync(IntPtr hwnd,int cmd);
  internal static string Clean(string title){
   var match=Regex.Match(title??"", @"^(?:\d+:\s*)?(.+?)\s*[-–—]\s*Google\s+(?:Таблицы|Sheets)(?:,\s*(?:профиль|profile)\s+.*?)?(?:\s+[-—–]\s+.*)?$",RegexOptions.IgnoreCase);
   return match.Success?match.Groups[1].Value.Trim():"";
  }
  static Tab Visible(IntPtr w){
   if(!IsWindowVisible(w))return null;
   var text=new StringBuilder(1024);
   if(GetWindowText(w,text,text.Capacity)==0)return null;
   string title=Clean(text.ToString());if(title.Length==0)return null;
   uint pid;GetWindowThreadProcessId(w,out pid);
   using(var p=Process.GetProcessById((int)pid)){
    string name=p.ProcessName.ToLowerInvariant();
    if(!new[]{"browser","yandex","yandexbrowser","chrome","msedge"}.Contains(name))return null;
    return new Tab{title=title,book="window_"+w.ToInt64(),window=w.ToInt64(),pid=(int)pid,active=true};
   }
  }
  internal static Tab[] Supplement(Tab[] tabs){
   var result=tabs.ToList();
   try{EnumWindows((w,data)=>{
    try{
     var candidate=Visible(w);
     if(candidate!=null&&!tabs.Any(x=>String.Equals((x.title??"").Trim(),candidate.title,StringComparison.OrdinalIgnoreCase)))result.Add(candidate);
    }catch{}
    return true;
   },IntPtr.Zero);}catch{}
   return result.ToArray();
  }
  internal static bool Focus(Tab t){
   try{
    IntPtr w=new IntPtr(t.window);var now=Visible(w);
    if(now==null||now.window!=t.window||now.title!=t.title||now.pid!=t.pid)return false;
    if(IsIconic(w))ShowWindowAsync(w,9);
    return SetForegroundWindow(w);
   }catch{return false;}
  }
 }
}
