using System;
using System.IO;
using System.Drawing;
using System.Diagnostics;
using System.Windows.Forms;
using System.Threading.Tasks;

namespace SheetBridge {
 internal sealed class Welcome:Form {
  readonly Color green=Color.FromArgb(0,104,82),muted=Color.FromArgb(72,96,98);
  readonly bool update;
  readonly Action setup;
  readonly ComboBox profiles;
  readonly CheckBox startup;
  readonly Label heading,hint,steps,status;
  readonly Button primary,open,remove,alternate;
  readonly Timer poll=new Timer{Interval=2300};
  int checks;
  bool ready,checking,edge=true,connected,temporary;
  string saved="";
  string folder=Path.Combine(Wire.Home,"Browser");
  T Put<T>(T c,int x,int y,int w,int h,string t) where T:Control{
   c.SetBounds(x,y,w,h);c.Text=t;Controls.Add(c);return c;
  }
  Label L(int x,int y,int w,int h,string text,int size=10,bool bold=false){
   return Put(new Label{UseMnemonic=false,Font=new Font("Segoe UI",size,bold?FontStyle.Bold:FontStyle.Regular)},x,y,w,h,text);
  }
  Button B(int x,int y,int w,int h,string text,Action click){
   var b=Put(new Button{FlatStyle=FlatStyle.Flat,BackColor=Color.White,Cursor=Cursors.Hand},x,y,w,h,text);
   b.FlatAppearance.BorderColor=Color.FromArgb(190,209,204);
   b.Click+=(s,e)=>{try{click();}catch(Exception ex){Error(ex.Message);}};
   return b;
  }
  internal static int Pick(string[] names,string preferred){
   return names.Length==1?0:Array.IndexOf(names,preferred);
  }
  internal Welcome(Action install,Action uninstall){
   update=uninstall!=null;setup=install;ready=setup==null;
   Text="SheetBridge 4.7.1   •   Настройка";
   AutoScaleMode=AutoScaleMode.Dpi;AutoScaleDimensions=new SizeF(96,96);
   BackColor=Color.White;ForeColor=Color.FromArgb(22,51,55);Font=new Font("Segoe UI",10);
   ClientSize=new Size(604,498);StartPosition=FormStartPosition.CenterScreen;
   FormBorderStyle=FormBorderStyle.FixedDialog;MaximizeBox=false;
   L(25,18,280,24,"SHEETBRIDGE    /    4.7.1",10,true).ForeColor=green;
   remove=B(401,12,177,30,"Удалить регистрацию",()=>{
    if(uninstall!=null&&MessageBox.Show(this,"Удалить регистрацию SheetBridge и локальные данные входа? Копии книг останутся на диске.","SheetBridge",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes){
     uninstall();DialogResult=DialogResult.Cancel;
    }
   });
   remove.Visible=uninstall!=null;
   heading=L(23,51,560,39,ready?"Подключение браузера":uninstall==null?"Установка SheetBridge":"Обновление SheetBridge",18,true);
   hint=L(25,100,552,54,"",10);hint.ForeColor=muted;
   L(25,158,198,28,"Профиль Edge",11,true);
   profiles=Put(new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList},226,155,352,32,"");
   startup=Put(new CheckBox(),26,191,550,33,"Открывать Edge с этим профилем при входе в Windows");
   steps=L(25,239,552,84,"");
   status=L(25,327,552,68,"");status.ForeColor=green;
   primary=B(26,398,552,45,"",Run);
   primary.BackColor=green;primary.ForeColor=Color.White;primary.Font=new Font(Font,FontStyle.Bold);primary.FlatAppearance.BorderSize=0;
   alternate=B(26,451,240,34,"Другой браузер",()=>{edge=!edge;connected=false;checks=0;status.Text="";Explain();});
   open=B(350,451,228,34,ready?"Закрыть":"Отмена",()=>{DialogResult=ready?DialogResult.OK:DialogResult.Cancel;});
   profiles.SelectedIndexChanged+=(a,b)=>{connected=false;Explain();};
   poll.Tick+=async(a,b)=>await Check();
   FormClosed+=(a,b)=>poll.Dispose();
#if TEST
   profiles.Items.Add("Default");profiles.SelectedIndex=0;
#else
   try{
    string[] names=EdgeStart.Profiles();
    try{saved=EdgeStart.Current();}catch{}
    temporary=EdgeStart.Temporary();
    profiles.Items.AddRange(names);profiles.SelectedIndex=Pick(names,saved);
    if(temporary)Error("Включены временные профили Edge. Проверьте ForceEphemeralProfiles с администратором.");
    EdgeStart.Binary();
   }catch{edge=false;}
   Shown+=async(a,b)=>{if(ready){poll.Start();await Check();}};
#endif
   Explain();
  }
  void Explain(){
   profiles.Enabled=edge&&profiles.Items.Count>0;
   startup.Enabled=edge&&!temporary&&profiles.SelectedIndex>=0;
   startup.Checked=startup.Enabled&&saved!=""&&saved==profiles.SelectedItem as string;
   hint.Text=ready?"Папка расширения находится в %LOCALAPPDATA%\\SheetBridge\\Browser. Если Excel открыт, после установки перезапустите его.":"Программа настроит надстройку Excel и подключение браузера для текущей учётной записи Windows. Сохраните работу и закройте окно SheetBridge.";
   steps.Text=!edge?"Скопируем путь к папке расширения и откроем инструкцию для Chrome и Яндекс Браузера. Путь заменит содержимое буфера обмена.":
    profiles.Items.Count>1&&profiles.SelectedIndex<0?"В Edge откройте edge://version и выберите выше последнюю папку из строки «Путь к профилю». Можно продолжить с профилем браузера по умолчанию.":
    "Откроем настройки Edge и скопируем путь к расширению в буфер обмена. При первом подключении включите режим разработчика и загрузите распакованную папку через Ctrl+V.";
   primary.Text=(ready?"":update?"Обновить и ":"Установить и ")+(edge?(ready?"Открыть Edge и скопировать путь":"открыть Edge"):(ready?"Открыть инструкцию":"открыть инструкцию"));
   alternate.Text=edge?"Chrome или Яндекс Браузер":"Подключить Edge";
  }
  void Error(string text){status.Text=text;status.ForeColor=Color.FromArgb(151,57,25);}
  void Run(){
   if(connected){DialogResult=DialogResult.OK;return;}
   if(!ready){
    UseWaitCursor=true;
    try{setup();}finally{UseWaitCursor=false;}
    ready=true;remove.Visible=false;open.Text="Открыть SheetBridge";heading.Text="SheetBridge установлен";
    hint.Text="Для подключения достаточно одной копии расширения. После установки перезапустите Excel, если он уже был открыт.";
   }
   if(!File.Exists(Path.Combine(folder,"manifest.json")))throw new IOException("Не найдена папка расширения. Повторите установку.");
   checks=0;status.ForeColor=green;status.Text="Ожидаю ответа расширения…";
   bool copied=true;
   try{Clipboard.SetText(folder);}catch{copied=false;Error("Буфер обмена занят. Выберите папку %LOCALAPPDATA%\\SheetBridge\\Browser.");}
   steps.Text=(copied?"Путь скопирован. ":"")+(edge?"В edge://extensions включите «Режим разработчика» → «Загрузить распакованное расширение» → Ctrl+V → «Выбор папки». Для обновления нажмите ↻ на карточке SheetBridge.":"Если расширение уже установлено из магазина, перезапустите браузер. Иначе подключите папку Browser по инструкции.");
   primary.Text=edge?"Снова открыть Edge и скопировать путь":"Снова открыть инструкцию";
   poll.Start();
   if(!edge){Process.Start(Path.Combine(Wire.Home,"Guide.html"));return;}
   string profile=profiles.SelectedItem as string;
   if(startup.Enabled&&startup.Checked&&saved!=profile){
    try{EdgeStart.Enable(profile);saved=profile;}
    catch(Exception e){startup.Checked=false;MessageBox.Show(this,e.Message,"Автозапуск Edge");}
   }else if(startup.Enabled&&!startup.Checked&&saved!=""&&saved==profile){
    EdgeStart.Remove();saved="";
   }
   var args=profile==null?"":EdgeStart.Args(profile)+" ";
   Process.Start(EdgeStart.Binary(),args+"edge://extensions/");
  }
  async Task Check(){
   if(checking||!ready||IsDisposed||connected)return;
   checking=true;
   bool target=edge;
   try{
    string result=await Task.Run(()=>Wire.ProbeBrowser(target));
    if(IsDisposed||target!=edge)return;
    if(result==""){
     if(++checks>=4)Error("Нет ответа. Откройте Google Таблицу, проверьте расширение в нужном профиле и перезапустите браузер. Проверка продолжается.");
     return;
    }
    checks=0;
    if(result=="other"||result=="old"){status.Text="Вижу другой браузер или прежнюю версию. Проверьте карточку SheetBridge в выбранном браузере и нажмите ↻.";return;}
    if(result!="4.7.0"){status.Text="Расширение "+result+" подключено. Для обновления нажмите ↻ на его карточке.";return;}
    connected=true;
    heading.Text=edge?"Связь с Edge установлена":"Связь с браузером установлена";
    status.ForeColor=green;status.Text="Получен ответ SheetBridge "+result+". Откройте Google Таблицу и выберите листы в Excel.";
    steps.Text="В Excel щёлкните правой кнопкой мыши по ярлыку листа → «Копировать в Google Таблицы» → название нужной таблицы.";
    primary.Text="Готово";profiles.Enabled=startup.Enabled=false;alternate.Visible=false;open.Visible=false;
   }catch(Exception e){if(!IsDisposed)Error(e.Message);}finally{checking=false;}
  }
 }
}
