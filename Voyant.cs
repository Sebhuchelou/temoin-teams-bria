using System;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Diagnostics;
using System.Windows.Automation;
using System.Xml;
using System.Linq;
using System.Text.RegularExpressions;
using System.Net.WebSockets;
using System.IO.Ports;
using System.Runtime.InteropServices;
using Microsoft.Win32;

using F=System.Windows.Forms;
using System.Drawing;
using System.Reflection;
class Voyant {
 static volatile bool stop,sleep,ring,call;
 static volatile int bria=3,teams=3;
 static long lastBria,lastUI,lastTeams;
 static string[] titles={"Disponible","Occupé","Bleu","Éteint","Sonnerie Bria","Appel Teams","Appel Bria"};
 static string BasePresence(string value){
  return Regex.Replace(value, @",\s*(?:absent(?:\(e\)|e)? du bureau|out of office)\s*$", "", RegexOptions.IgnoreCase).Trim();
 }
 static int Map(string s){
  s=BasePresence(s);
  s=Regex.Replace(s.Normalize(NormalizationForm.FormD).ToLowerInvariant(),"[^a-z]","");
  if(Regex.IsMatch(s,"^(available|disponible)$"))return 0;
  if(Regex.IsMatch(s,"^(calling|outgoingcall|incomingcall|sonnerie|ringing|incall|enappel|encoursdappel|onthephone|encommunication|inaconferencecall|inaconference|inacall)$"))return 5;
  if(Regex.IsMatch(s,"^(busy|occupee?|away|absente?|berightback|deretourbientot|donotdisturb|nepasderanger|inameeting|enreunion|presenting|enpresentation|dnd|apparaitreabsent)$"))return 1;
  return 3;
 }
 static string logs=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),@"AppData\Local\Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams\Logs");
 static string Presence(){
  if(!Directory.Exists(logs))return "Journaux absents";
  foreach(var file in new DirectoryInfo(logs).GetFiles().Where(z=>Regex.IsMatch(z.Extension,@"^\.(log|txt)$",RegexOptions.IgnoreCase)).OrderByDescending(f=>f.LastWriteTimeUtc).Take(6)){
   try{
    using(var f=new FileStream(file.FullName,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete)){
     f.Position=Math.Max(0,f.Length-2400000);
     using(var reader=new StreamReader(f)){
      var hits=Regex.Matches(reader.ReadToEnd(),@"SetTaskbarIconOverlay[^\r\n]*?,\s*(?:.tat|status)\s+([^\r\n]+)",RegexOptions.IgnoreCase);
      if(hits.Count>0)return hits[hits.Count-1].Groups[1].Value.Trim();
     }
    }
   }catch{}
  }return "Inconnu";
 }
 static bool Running(string n){var p=Process.GetProcessesByName(n);foreach(var q in p)q.Dispose();return p.Length>0;}
 static void PollLog(){
  while(!stop){
   try{bool running=Running("ms-teams");string log=running?BasePresence(Presence()):"";teams=running?Map(log):3;
   teamsLabel=!running?"fermé ou inaccessible":teams==3?(Regex.IsMatch(log,"^(offline|hors connexion|hors ligne|déconnecté)$",RegexOptions.IgnoreCase)?"hors ligne":"statut indisponible"):titles[teams];Interlocked.Exchange(ref lastTeams,DateTime.UtcNow.Ticks);}catch{teams=3;teamsLabel="lecture impossible";}
   Thread.Sleep(1800);
  }
 }

 static volatile int uiBria=3;
 static volatile bool slim;
 static long lastSlim; // Time of the last Teams call event, not the last log scan.
 static string Norm(string text){
  return Regex.Replace((text??"").Normalize(NormalizationForm.FormD).ToLowerInvariant(),@"\p{Mn}","").Replace('’','\'');
 }
 static bool Match(string s,string pat){return Regex.IsMatch(s,pat,RegexOptions.IgnoreCase);}
 static int Hint(string text){
  string n=Norm(text);
  if(Match(n,@"\b(incoming (audio |video )?call|appel (audio |video )?entrant|vous appelle|is calling you|appel sortant|outgoing call|num[eé]rotation en cours|dialing|ringback|cancel call|annuler l.appel)\b"))return 1;
  if(Match(n,@"^(calling|appel en cours|connexion de l.appel|sonnerie en cours)(\b|…)"))return 1;
  if(Match(n,@"\b(hang ?up|raccrocher|quitter l.appel|end call|leave call|terminer l.appel|mettre fin a l.appel|fin de l.appel|leave meeting|quitter la reunion|call in progress|en communication)\b"))return 2;
  return 0;
 }
 static bool TeamsOutgoingControl(string name,string id){
  return Match(name,@"^(cancel (the )?call|annuler l.appel)(?:\s*\([^)]*\))?$")||
   Match(id,@"^(calling[-_])?cancel[-_]?call(?:[-_]button)?$");
 }
 static bool TeamsAnswerControl(string name,string id){
  return Match(name,@"^(answer|accept|repondre a|accepter|decrocher|prendre) (?:the |l.)?(?:(?:audio|video) call|call|appel(?: audio| video)?)(?:\s*\([^)]*\))?$")||
   Match(id,@"^(?:incoming[-_]call[-_])?(?:answer|accept)[-_]?(?:audio|video|call)(?:[-_]button)?$");
 }
 static bool TeamsDeclineControl(string name,string id){
  return Match(name,@"^(decline|reject|refuser|rejeter|ignorer) (?:the |l.)?(?:call|appel)(?:\s*\([^)]*\))?$")||
   Match(id,@"^(?:incoming[-_]call[-_])?(?:decline|reject)[-_]?call(?:[-_]button)?$");
 }
 static bool TeamsIncomingControls(bool answer,bool decline,bool reply,bool dismiss){
  return (answer&&(decline||dismiss))||(decline&&reply);
 }
 static int TeamsWindowState(AutomationElement window,Condition buttons,bool notification){
  bool answer=false,decline=false,reply=false,dismiss=false,outgoing=false,microphone=false,leave=false;
  foreach(AutomationElement button in window.FindAll(TreeScope.Descendants,buttons)){
   try{
    var info=button.Current;
    if(!info.IsEnabled||info.IsOffscreen)continue;
    string name=Norm(info.Name),id=Norm(info.AutomationId);
    answer|=TeamsAnswerControl(name,id);
    decline|=TeamsDeclineControl(name,id);
    reply|=Match(name,@"^(reply|repondre|accept|accepter|decrocher)(?:\s*\([^)]*\))?$");
    dismiss|=Match(name,@"^(decline|reject|refuser|rejeter|ignorer)(?:\s*\([^)]*\))?$");
    if(notification)continue;
    outgoing|=TeamsOutgoingControl(name,id);
    microphone|=Match(name,@"^(mute|unmute|activer le micro|desactiver le micro|couper le micro|reactiver le micro)(?:\s*\([^)]*\))?$");
    leave|=Match(name,@"^(hang up|raccrocher|leave(?: call| meeting)?|end call|quitter(?: l.appel| la reunion)?|terminer l.appel)(?:\s*\([^)]*\))?$")||
      Match(id,@"^(?:calling[-_])?(?:hang[-_]?up|end[-_]?call|call[-_]?end|leave[-_]?call)(?:[-_]button)?$");
   }catch{}
  }
  if(outgoing||TeamsIncomingControls(answer,decline,reply,dismiss))return 1;
  return microphone&&leave?2:0;
 }
 static int WindowState(AutomationElement w,bool isTeams,Condition buttons){
  bool yes=false,no=false,mic=false,leave=false,ringHint=false;
  int h=Hint(w.Current.Name);
  foreach(AutomationElement b in w.FindAll(TreeScope.Descendants,buttons)){
   try{
    if(!b.Current.IsEnabled)continue;
    string n=Norm(b.Current.Name),id=Norm(b.Current.AutomationId);
    if(Match(n,@"^(answer|accept|repondre|accepter|decrocher|prendre l.appel)\b")||Match(id,@"(answer|accept)[-_]?(audio|video|call)"))yes=true;
    if(Match(n,@"^(decline|reject|refuser|rejeter|ignorer)\b")||Match(id,@"(decline|reject)[-_]?call"))no=true;
    if((!isTeams||!b.Current.IsOffscreen)&&Match(n,@"^(mute|unmute|activer le micro|desactiver le micro|couper le micro|reactiver le micro)\b"))mic=true;
    if((!isTeams||!b.Current.IsOffscreen)&&Match(n,@"^(leave|quitter)\b"))leave=true;
    if(Hint(n)==1&&(!isTeams||!b.Current.IsOffscreen))ringHint=true;
    if((Hint(n)==2&&(!isTeams||!b.Current.IsOffscreen))||(!isTeams||!b.Current.IsOffscreen)&&Match(id,@"hang[-_]?up|end[-_]?call|call[-_]?end|leave[-_]?call"))h=2;
   }catch{}
  }
  if(yes&&no)return 1;
  if(h==2||(isTeams&&mic&&leave))return 2;
  return ringHint?1:h;
 }
 static void PollUI(){
  var buttons=new PropertyCondition(AutomationElement.ControlTypeProperty,ControlType.Button);
  while(!stop){
   int th=0,bh=0;
   try{
    foreach(AutomationElement w in AutomationElement.RootElement.FindAll(TreeScope.Children,Condition.TrueCondition)){
     try{
      string proc;using(var pr=Process.GetProcessById(w.Current.ProcessId)){proc=pr.ProcessName.ToLowerInvariant();}
      bool team=proc=="ms-teams"||proc=="teams";
      bool phone=Match(proc,@"^bria(enterprise|solo|teams)?$");
      if(!team&&!phone){
       if(proc=="msedgewebview2"&&Match(w.Current.Name??"",@"\bMicrosoft Teams\b"))team=true;
       else if(proc=="shellexperiencehost"||proc=="shellhost"){
        if(w.Current.IsOffscreen)continue;
        string app=w.Current.Name??"";
        if(!Match(app,@"\b(teams|bria)\b")){
         foreach(AutomationElement text in w.FindAll(TreeScope.Descendants,new PropertyCondition(AutomationElement.ControlTypeProperty,ControlType.Text))){
          string val=text.Current.Name??"";
          if(Match(val,@"^(Microsoft Teams|Teams|Bria|Bria Enterprise)$")){app=val;break;}
         }
        }
        if(!Match(app,@"\b(teams|bria)\b"))continue;
        if(Match(app,"bria")){if(WindowState(w,false,buttons)==1)bh=1;}
        else if(TeamsWindowState(w,buttons,true)==1&&th!=2)th=1;
        continue;
       }else continue;
      }
      int wh=team?TeamsWindowState(w,buttons,false):WindowState(w,false,buttons);
      if(team&&wh!=0)th=Math.Max(th,wh);
      if(phone&&wh!=0&&bh!=1)bh=wh;
     }catch{}
    }
   }catch{}
   uiBria=bh==1?4:bh==2?6:3;
   ring=th==1;call=th==2;Interlocked.Exchange(ref lastUI,DateTime.UtcNow.Ticks);Thread.Sleep(400);
  }
 }
 static bool SlimState(string data,bool active){
  int latest=SlimEvent(data);
  return latest==0?active:latest==1;
 }
 static int SlimEvent(string data){
  int latest=0;
  foreach(Match m in Regex.Matches(data,@"WindowContentProtectionProvider:\s*(SetWindowContentProtection|UnregisterCall)\b",RegexOptions.IgnoreCase))
   latest=m.Groups[1].Value.StartsWith("Set",StringComparison.OrdinalIgnoreCase)?1:2;
  return latest;
 }
 static void PollSlim(){
  var offsets=new System.Collections.Generic.Dictionary<string,long>();bool first=true;
  while(!stop){
   try{
    if(sleep||!Running("ms-teams")||!Directory.Exists(logs)){slim=false;offsets.Clear();first=true;}
    else{
     foreach(var file in new DirectoryInfo(logs).GetFiles("MSTeamsNM_SlimCore_*.log").OrderByDescending(z=>z.LastWriteTimeUtc).Take(3).Reverse()){
      using(var f=new FileStream(file.FullName,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete)){
       long pos;if(!offsets.TryGetValue(file.Name,out pos))pos=first?f.Length:0;
       if(pos>f.Length)pos=0;
       f.Position=Math.Max(pos,f.Length-131072);
       if(f.Position<f.Length)using(var sr=new StreamReader(f,Encoding.UTF8,true,4096,true)){
        int ev=SlimEvent(sr.ReadToEnd());
        if(ev!=0){slim=ev==1;Interlocked.Exchange(ref lastSlim,slim?DateTime.UtcNow.Ticks:0);}
       }
       offsets[file.Name]=f.Position;
      }
     }
     first=false;
    }
   }catch{}
   Thread.Sleep(600);
  }
 }
 static int Parse(string msg){
  if(msg.IndexOf('<')<0)return -1;
  var doc=new XmlDocument();doc.XmlResolver=null;
  using(var xr=XmlReader.Create(new StringReader(msg.Substring(msg.IndexOf('<')).Trim()),new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null}))doc.Load(xr);
  var n=doc.SelectSingleNode("//*[local-name()='status' and @type='call']");
  if(n==null)return -1;
  int value=3;
  foreach(XmlNode x in n.SelectNodes(".//*[local-name()='state' or local-name()='holdStatus']")){
   switch(x.InnerText.Trim().ToLowerInvariant()){
    case "connecting":case "dialing":case "alerting":case "ringing":case "incoming":return 4;
    case "connected":case "localhold":case "remotehold":case "onhold":case "established":value=6;break;
   }
  }return value;
 }
 static async Task Ask(ClientWebSocket ws,string type){
  string body="<?xml version=\"1.0\" encoding=\"utf-8\"?><status><type>"+type+"</type></status>";
  string req="GET /status\r\nUser-Agent: TestVoyantBria\r\nTransaction-ID: "+Guid.NewGuid().ToString("N")+"\r\nContent-Type: application/xml\r\nContent-Length: "+Encoding.UTF8.GetByteCount(body)+"\r\n\r\n"+body;
  using(var ct=new CancellationTokenSource(2000))await ws.SendAsync(new ArraySegment<byte>(Encoding.UTF8.GetBytes(req)),WebSocketMessageType.Text,true,ct.Token);
 }
 static async Task Bria(){
  bool warn=false;
  while(!stop){
   try{
    if(!sleep&&(Running("BriaEnterprise")||Running("Bria")||Running("BriaSolo")||Running("BriaTeams"))){
     briaLabel="connexion";using(var ws=new ClientWebSocket()){
      // Same default WebSocket proxy selection as the V5 script.
      using(var ct=new CancellationTokenSource(3000))await ws.ConnectAsync(new Uri("wss://cpclientapi.softphone.com:9002/counterpath/socketapi/v1"),ct.Token);
      await Ask(ws,"phone");
      var buf=new byte[8192];var stream=new MemoryStream();
      var until=DateTime.UtcNow.AddSeconds(8);var poll=DateTime.MinValue;
      Task<WebSocketReceiveResult> pending=null;
      while(!stop&&!sleep&&DateTime.UtcNow<until){
       if(DateTime.UtcNow>=poll){await Ask(ws,"call");poll=DateTime.UtcNow.AddSeconds(2);}
       if(pending==null)pending=ws.ReceiveAsync(new ArraySegment<byte>(buf),CancellationToken.None);
       if(await Task.WhenAny(pending,Task.Delay(150))!=pending)continue;
       var part=await pending;pending=null;
       if(part.MessageType==WebSocketMessageType.Close)break;
       stream.Write(buf,0,part.Count);if(stream.Length>524288)break;
       if(!part.EndOfMessage)continue;
       string msg=Encoding.UTF8.GetString(stream.ToArray());stream.SetLength(0);
       if(Regex.IsMatch(msg,@"^POST\s*/statusChange",RegexOptions.IgnoreCase)){
        if(Regex.IsMatch(msg,@"<event\s+[^>]*type\s*=\s*[""']call[""']",RegexOptions.IgnoreCase)){
         int evt=Parse(msg);if(evt>=0){bria=evt;Interlocked.Exchange(ref lastBria,DateTime.UtcNow.Ticks);}
         poll=DateTime.MinValue;
        }
        continue;
       }
       if(Regex.IsMatch(msg,@"^HTTP/\S+\s+(401|403|503)\b"))throw new IOException("API indisponible ou accès refusé. Vérifie la demande TestVoyantBria.");
       if(!Regex.IsMatch(msg,@"^HTTP/\S+\s+200\b"))continue;
       int state=Parse(msg);
       if(state>=0){if(lastBria==0||warn)apiError="";bria=state;briaLabel="libre";warn=false;Interlocked.Exchange(ref lastBria,DateTime.UtcNow.Ticks);until=DateTime.UtcNow.AddSeconds(8);}
      }
     }
     if(!stop&&!sleep)throw new IOException("Aucun état d’appel reçu ou liaison fermée.");
    }
   }catch(Exception ex){if(!warn){apiError=ex.GetBaseException().Message;warn=true;}}
   bria=3;briaLabel=warn?"indisponible":"fermé ou inaccessible";await Task.Delay(3200);
  }
 }
 static int Choose(int t,int b,bool r,bool c){
  if(c)return 6;
  if(r)return 5;
  if(b==4)return 4;
  if(t==5||b==6)return 6;
  return t;
 }
 static bool TeamsLogCall(bool active,long age){return active&&age>=0&&age<20*TimeSpan.TicksPerSecond;}
 static bool Fresh(ref long stamp,int seconds){long age=DateTime.UtcNow.Ticks-Interlocked.Read(ref stamp);return age>=0&&age<seconds*10000000L;}
 static void Start(ThreadStart f){var t=new Thread(new ThreadStart(()=>{while(!stop){try{f();}catch{Thread.Sleep(3000);}}}));t.IsBackground=true;t.Start();}

 [DllImport("cfgmgr32.dll",CharSet=CharSet.Unicode)]
 static extern int CM_Locate_DevNodeW(out uint node,string id,uint flags);
 static string Detect(){
  return PortFor(@"USB\VID_1209&PID_0004&MI_00")??PortFor(@"USB\VID_1209&PID_0003");
 }
 static string PortFor(string id){
  string result=null;
  using(var key=Registry.LocalMachine.OpenSubKey(@"SYSTEM\CurrentControlSet\Enum\"+id)){
   if(key==null)return null;
   foreach(string suffix in key.GetSubKeyNames()){
    uint node;
    if(CM_Locate_DevNodeW(out node,id+@"\"+suffix,0)!=0)continue;
    using(var dev=key.OpenSubKey(suffix+@"\Device Parameters")){
     if(dev==null)continue;
     var name=dev.GetValue("PortName") as string;
     if(name==null||!Regex.IsMatch(name,"^COM[0-9]+$"))continue;
     if(result!=null)throw new Exception("Plusieurs boutons. Branche un seul bouton.");
     result=name;
    }
   }
  }
  return result;
 }
 static byte Code(int state){return new byte[]{1,2,0,0,3,4,2}[state];}

 static int Rate(byte code){return new int[]{9600,19200,38400,57600,230400}[code];}
 static bool Send(SerialPort p,byte v,bool backup){
  // The control request reaches the V7.2 even if bulk data cannot pass.
  if(backup){
   if(p.BaudRate!=115200)p.BaudRate=115200;
   p.BaudRate=Rate(v);
  }
  try{
   p.DiscardInBuffer();
   p.Write(new byte[]{v},0,1);
   foreach(byte expected in new byte[]{86,55,58,v})if(p.ReadByte()!=expected)return false;
   return true;
  }catch(TimeoutException){return false;}
 }
 static void Pause(int t){while(!stop&&t>0){Thread.Sleep(50);t-=50;}}
 static int Check(){
  if(Map("Occupé(e)")!=1||Map("Absent")!=1||Map("Disponible")!=0||Map("Offline")!=3||Map("En appel")!=5||Choose(0,6,true,false)!=5||Choose(0,4,false,false)!=4)return 2;
  foreach(string n in new[]{"ringing","connected","idle"})if(Parse("<status type='call'><participant><state>"+n+"</state></participant></status>")!=(n=="ringing"?4:n=="connected"?6:3))return 3;
  if(Code(Choose(1,6,false,false))!=2||Code(Choose(3,3,false,false))!=0||Code(Choose(0,3,false,false))!=1||Code(Choose(3,4,false,false))!=3||Code(Choose(0,3,false,true))!=2||Code(Choose(5,3,false,false))!=2||Code(Choose(0,3,true,false))!=4||Choose(0,6,false,false)!=6)return 4;
  if(Rate(Code(0))!=19200||Rate(Code(1))!=38400||Rate(Code(5))!=230400||Rate(Code(3))!=9600||Rate(Code(4))!=57600)return 6;
  if(Parse("<status type='call'><participant><state>connecting</state></participant></status>")!=4)return 7;
  if(Hint("Appel vidéo entrant")!=1||Hint("Annuler l’appel")!=1||Hint("Raccrocher (Ctrl+Maj+H)")!=2||Hint("Clavardage")!=0)return 8;
  if(!SlimState("WindowContentProtectionProvider: SetWindowContentProtection",false)||SlimState("WindowContentProtectionProvider: UnregisterCall",true))return 9;
  if(!TeamsLogCall(true,0)||TeamsLogCall(true,20*TimeSpan.TicksPerSecond)||TeamsLogCall(false,0)||SlimEvent("other")==1)return 10;
  if(SlimEvent("WindowContentProtectionProvider: SetWindowContentProtection\nWindowContentProtectionProvider: UnregisterCall")!=2)return 11;
  if(TeamsIncomingControls(false,false,true,true)||TeamsOutgoingControl("message : annuler l'appel","")||
     !TeamsIncomingControls(TeamsAnswerControl("accepter l'appel",""),TeamsDeclineControl("refuser l'appel",""),false,false)||
     !TeamsOutgoingControl("annuler l'appel","")||Code(Choose(0,3,true,true))!=2)return 12;
  Console.WriteLine("Tests OK. Port : "+(Detect()??"aucun"));return 0;
 }
 static volatile int desired=3;
 static volatile string teamsLabel="initialisation",briaLabel="initialisation";
 static string[] color={"VERT","ROUGE","BLEU","ETEINT","ROUGE CLIGNOTANT","ROUGE / BLEU","ROUGE"};
 static void Decide(){

  while(!stop){
   bool ui=Fresh(ref lastUI,5);
   int t=Fresh(ref lastTeams,7)?teams:3;
   int b=Fresh(ref lastBria,8)?bria:3;
   bool fromWindow=!Fresh(ref lastBria,8)&&ui&&uiBria!=3;
   if(fromWindow)b=uiBria;
   bool sc=TeamsLogCall(slim,DateTime.UtcNow.Ticks-Interlocked.Read(ref lastSlim));
   int state=sleep?3:Choose(t,b,ui&&ring,(ui&&call)||(sc&&!(ui&&ring)));
   desired=state;
   teamView=ui&&ring?"Sonnerie":ui&&call?"Appel":sc?"Appel":teamsLabel;
   briaView=b==3?briaLabel:titles[b]+(fromWindow?" (fenêtre)":"");
   Thread.Sleep(120);
  }
 }
 static volatile string teamView="Initialisation",briaView="Initialisation",usb="Recherche du bouton",apiError="";
 static volatile bool linked=false;
 static void SerialLoop(){
   string notice="";

   while(!stop){
    string name="";
    try{
     name=Detect();
     if(name==null){if(notice!="wait"){usb="En attente du bouton";linked=false;notice="wait";}Pause(950);continue;}
     using(var p=new SerialPort(name,115200)){
      int failures=0;p.ReadTimeout=240;p.WriteTimeout=400;p.DtrEnable=true;p.RtsEnable=true;p.Open();Pause(280);
      usb=name+" · Connexion";notice="";
      try{
       int prev=-1;var timer=Stopwatch.StartNew();
       while(!stop){
        int target=desired;
        if(prev!=target||timer.ElapsedMilliseconds>=900){
         bool backup=failures>=2;
         bool ok=Send(p,Code(target),backup);
         failures=ok?0:Math.Min(3,failures+1);
         timer.Restart();

         linked=ok;
         usb=name+(ok?" · Commande confirmée":backup?" · Secours, sans confirmation":" · En attente de confirmation");

         if(!ok&&Detect()!=name)throw new IOException("Bouton débranché.");
         prev=target;
        }
        Pause(150);
       }
      }finally{try{Send(p,0,failures>=2);}catch{}}
     }
    }catch(Exception e){
     string info=name+" | "+(e is UnauthorizedAccessException?"Accès refusé. Ferme les autres fenêtres utilisant le port.":e is TimeoutException?"Pas de réponse USB dans le délai prévu.":e.Message);
     linked=false;usb=info;notice=info;
     
     Pause(4000);
    }
   }
 }
 static Icon[] lamps=new Icon[5];
 static string[] meaning={"Disponible","Occupé","Bleu","Éteint","Sonnerie Bria","Sonnerie Teams","Appel en cours"};
 static F.NotifyIcon tray;
 static F.ToolStripMenuItem mstart,mt,mb,mu,mstate;
 static bool auto;
 static Thread transport;
 static string linkPath=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Startup),"Voyant Teams Bria V7.lnk");
 static int Lamp(int status,long tick){
  if(status==5)return (tick/400)%2==0?1:2;
  if(status==4)return (tick/400)%2==0?1:4;
  if(status==6)return 1;
  return status;
 }
 static void LoadIcons(){
  int i=0;
  foreach(string n in new[]{"green","red","blue","gray","pulse"}){
   using(var s=Assembly.GetExecutingAssembly().GetManifestResourceStream(n+".ico"))
   using(var ico=new Icon(s,SystemInformationSize()))lamps[i++]=(Icon)ico.Clone();
  }
 }
 static Size SystemInformationSize(){return F.SystemInformation.SmallIconSize;}
 static string Short(string s){return s.Replace("fermé ou inaccessible","fermé").Replace("statut indisponible","inconnu").Replace(" (fenêtre)","").Replace("Appel Bria","appel").Replace("Sonnerie Bria","sonnerie");}
 static string Tip(){
  string s="Teams : "+Short(teamView)+" | Bria : "+Short(briaView)+" | USB "+(linked?"OK":"?");
  if(s.Length>63)s=meaning[desired]+" | USB "+(linked?"OK":"à vérifier")+" | Double-clic pour le détail";
  return s.Length>63?s.Substring(0,63):s;
 }
 static bool SameLink(){
  if(!File.Exists(linkPath))return false;
  try{
   dynamic sh=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
   dynamic l=sh.CreateShortcut(linkPath);
   return String.Equals((string)l.TargetPath,F.Application.ExecutablePath,StringComparison.OrdinalIgnoreCase);
  }catch{return false;}
 }
 static void SetStart(bool enable){
  if(enable){
   if(!File.Exists(F.Application.ExecutablePath))throw new IOException("Fichier introuvable.");
   dynamic sh=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
   dynamic lnk=sh.CreateShortcut(linkPath);
   try{
    lnk.TargetPath=F.Application.ExecutablePath;
    lnk.Arguments="--tray";
    lnk.WorkingDirectory=F.Application.StartupPath;
    lnk.Description="Voyant Teams et Bria";
    lnk.IconLocation=F.Application.ExecutablePath+",0";
    lnk.Save();
   }finally{Marshal.FinalReleaseComObject(lnk);Marshal.FinalReleaseComObject(sh);}
  }else if(File.Exists(linkPath))File.Delete(linkPath);
  auto=File.Exists(linkPath);
  if(auto!=enable)throw new IOException("Windows n'a pas appliqué le changement.");
 }
 static void Toggle(){
  try{
  if(!auto&&File.Exists(linkPath)&&F.MessageBox.Show("Remplacer le raccourci de démarrage de la version précédente par celui de la V8 ?","Voyant",F.MessageBoxButtons.YesNo)!=F.DialogResult.Yes)return;
  SetStart(!auto);UpdateUI();}
  catch(Exception e){F.MessageBox.Show("Démarrage automatique indisponible. "+e.GetBaseException().Message,"Voyant");}
 }
 static string StatusSummary(){
  return "Statut du voyant : "+meaning[desired]+"\r\n\r\n"+
   "Teams : "+teamView+"\r\nBria : "+briaView+"\r\nUSB : "+usb+"\r\n\r\n"+
   (auto?"Démarrage avec Windows activé.":"Démarrage avec Windows désactivé.");
 }

 static StatusForm statusForm;
 sealed class StatusForm : F.Form {
  readonly F.Button startup=new F.Button(),hide=new F.Button(),quit=new F.Button();
  readonly Font heading=new Font("Segoe UI",17,FontStyle.Bold);
  readonly Font body=new Font("Segoe UI",11);
  string lastContent="";
  public StatusForm(){
   Text="Témoin Teams et Bria · 8.0.13";
   Font=new Font("Segoe UI",10);
   BackColor=Color.White;
   ClientSize=new Size(550,290);
   MinimumSize=new Size(500,310);
   StartPosition=F.FormStartPosition.CenterScreen;
   AutoScaleMode=F.AutoScaleMode.Font;
   DoubleBuffered=true;
   ResizeRedraw=true;
   Icon=lamps[0];
   var actions=new F.FlowLayoutPanel{Dock=F.DockStyle.Bottom,Height=58,
     FlowDirection=F.FlowDirection.LeftToRight,WrapContents=false,Padding=new F.Padding(16,8,0,0),
     BackColor=Color.FromArgb(238,243,242)};
   foreach(var item in new[]{startup,hide,quit}){
    item.FlatStyle=F.FlatStyle.System;
    item.AutoSize=true;
    item.MinimumSize=new Size(85,32);
    item.Margin=new F.Padding(4,0,4,0);
    actions.Controls.Add(item);
   }
   startup.Click+=(sender,e)=>Toggle();
   hide.Text="Masquer";hide.Click+=(sender,e)=>Hide();
   quit.Text="Quitter";quit.Click+=(sender,e)=>Quit();
   Controls.Add(actions);
   FormClosing+=(sender,e)=>{if(!stop&&e.CloseReason==F.CloseReason.UserClosing){e.Cancel=true;Hide();}};
   RefreshStatus();
  }
  public void RefreshStatus(){
   string content=StatusSummary();
   if(content==lastContent)return;
   lastContent=content;
   startup.Text=auto?"Désactiver le démarrage":"Démarrer avec Windows";
   Invalidate();
  }
  protected override void OnPaint(F.PaintEventArgs e){
   base.OnPaint(e);
   float scale=e.Graphics.DpiY/96f;
   int margin=(int)(22*scale), width=Math.Max(1,ClientSize.Width-2*margin);
   using(var brush=new SolidBrush(Color.FromArgb(25,47,54)))
   using(var accent=new SolidBrush(desired==0?Color.SeaGreen:desired==3?Color.SlateGray:Color.Firebrick))
   using(var format=new StringFormat(StringFormatFlags.NoWrap)){
    format.Trimming=StringTrimming.EllipsisCharacter;
    e.Graphics.DrawString(meaning[desired],heading,accent,new RectangleF(margin,17*scale,width,40*scale),format);
    var rows=new[]{"Teams   "+teamView,"Bria   "+briaView,"USB   "+usb,
       auto?"Démarrage avec Windows activé.":"Démarrage avec Windows désactivé."};
    for(int i=0;i<rows.Length;i++)
     e.Graphics.DrawString(rows[i],body,brush,new RectangleF(margin,(68+32*i)*scale,width,29*scale),format);
   }
  }
  protected override void Dispose(bool disposing){
   if(disposing){heading.Dispose();body.Dispose();}
   base.Dispose(disposing);
  }
 }
 static void Reveal(){
  if(statusForm==null||statusForm.IsDisposed)statusForm=new StatusForm();
  statusForm.RefreshStatus();
  statusForm.Show();
  statusForm.WindowState=F.FormWindowState.Normal;
  statusForm.Activate();
 }
 static void Quit(){stop=true;F.Application.ExitThread();}
 static void CreateUI(){
  LoadIcons();
  var menu=new F.ContextMenuStrip();
  mstate=new F.ToolStripMenuItem();mstate.Font=new Font("Segoe UI",10,FontStyle.Bold);menu.Items.Add(mstate);mstate.Click+=(s,e)=>Reveal();
  mt=new F.ToolStripMenuItem();mb=new F.ToolStripMenuItem();mu=new F.ToolStripMenuItem();
  foreach(var m in new[]{mt,mb,mu}){menu.Items.Add(m);m.Click+=(s,e)=>Reveal();}
  menu.Items.Add(new F.ToolStripSeparator());
  menu.Items.Add("Afficher les détails",null,(s,e)=>Reveal());
  mstart=new F.ToolStripMenuItem("Démarrer avec Windows");mstart.Click+=(s,e)=>Toggle();menu.Items.Add(mstart);
  menu.Items.Add("Quitter le voyant",null,(s,e)=>Quit());
  auto=SameLink();
  tray=new F.NotifyIcon{Icon=lamps[3],Text="Voyant Teams et Bria",ContextMenuStrip=menu};
  tray.MouseDoubleClick+=(s,e)=>{if(e.Button==F.MouseButtons.Left)Reveal();};
  UpdateUI();
 }
 static void UpdateUI(){
  int state=desired;var icon=lamps[Lamp(state,DateTime.UtcNow.Ticks/10000)];
  if(tray.Icon!=icon)tray.Icon=icon;
  string tip=Tip();if(tray.Text!=tip)tray.Text=tip;
  if(mstate.Text!=meaning[state])mstate.Text=meaning[state];
  string teamsText="Teams    "+teamView,briaText="Bria    "+briaView,usbText="USB    "+usb;
  if(mt.Text!=teamsText)mt.Text=teamsText;
  if(mb.Text!=briaText)mb.Text=briaText;
  mu.Text=usbText.Length>54?usbText.Substring(0,51)+"...":usbText;
  if(statusForm!=null&&statusForm.Visible)statusForm.RefreshStatus();
  mstart.Checked=auto;
  mstart.Text=auto?"Désactiver le démarrage avec Windows":"Démarrer avec Windows";
 }
 static void CopyFromVoyantToDesktop(){
  string temporary=null;
  try{
   var source=F.Application.ExecutablePath;
   var root=Path.GetPathRoot(source);
   if(!String.Equals(Path.GetDirectoryName(source),root,StringComparison.OrdinalIgnoreCase) ||
      !String.Equals(new DriveInfo(root).VolumeLabel,"VOYANT",StringComparison.OrdinalIgnoreCase))return;
   var desktop=Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
   if(String.IsNullOrEmpty(desktop)||!Directory.Exists(desktop))
    throw new DirectoryNotFoundException("Le dossier Bureau est inaccessible.");
   var dest=Path.Combine(desktop,"Témoin TEAMS_BRIA 8.0.13.exe");
   if(File.Exists(dest)&&File.ReadAllBytes(source).SequenceEqual(File.ReadAllBytes(dest)))return;
   temporary=Path.Combine(desktop,Guid.NewGuid().ToString("N")+".tmp");
   File.Copy(source,temporary);
   if(File.Exists(dest))File.Replace(temporary,dest,null);
   else File.Move(temporary,dest);
   temporary=null;
  }catch(Exception e){
   F.MessageBox.Show("Copie sur le Bureau impossible : "+e.Message,"Témoin Teams et Bria");
  }finally{
   if(temporary!=null){try{File.Delete(temporary);}catch(IOException){}catch(UnauthorizedAccessException){}}
  }
 }
 [STAThread]
 static int Main(string[] args){
  System.Net.ServicePointManager.SecurityProtocol=System.Net.SecurityProtocolType.Tls12;
  if(args.Contains("--check"))return Check();
  F.Application.EnableVisualStyles();
  F.Application.SetCompatibleTextRenderingDefault(false);
  if(args.Length==0)CopyFromVoyantToDesktop();
  if(args.Contains("--test-ui")){
   CreateUI();
   auto=true;apiError="";UpdateUI();
   if(!mstart.Checked||!StatusSummary().Contains("Windows activé."))return 24;
   auto=false;UpdateUI();
   if(mstart.Checked||!StatusSummary().Contains("Windows désactivé."))return 25;
   for(int i=0;i<=6;i++){desired=i;UpdateUI();if(tray.Text.Length>63||tray.Icon==null||mstate.Text!=meaning[i])return 20;}
   if(Lamp(5,0)!=1||Lamp(5,400)!=2||Lamp(4,400)!=4||Lamp(6,0)!=1||Lamp(6,400)!=1)return 21;
   linkPath=Path.Combine(Path.GetTempPath(),"VoyantTest-"+Guid.NewGuid().ToString("N")+".lnk");
   try{
    SetStart(true);
    dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
    dynamic test=shell.CreateShortcut(linkPath);
    if(!String.Equals((string)test.TargetPath,F.Application.ExecutablePath,StringComparison.OrdinalIgnoreCase)||test.Arguments!="--tray")return 22;
    SetStart(false);
   }catch(Exception ex){File.WriteAllText("test-error.txt",ex.ToString());return 23;}
   finally{if(File.Exists(linkPath))File.Delete(linkPath);}
   using(var f=new StatusForm())
   using(var bmp=new Bitmap(f.Width,f.Height)){
    f.CreateControl();
    f.DrawToBitmap(bmp,new Rectangle(Point.Empty,bmp.Size));
   }
   tray.Dispose();return 0;
  }
  if(!args.Contains("--tray")){
   try{
    var drive=new DriveInfo(Path.GetPathRoot(F.Application.ExecutablePath));
    if(drive.VolumeLabel=="VOYANT"){
     F.MessageBox.Show(
      "Dans le lecteur VOYANT, sélectionne Témoin TEAMS_BRIA.exe et fais Ctrl+C.\r\n"+
      "Ouvre un dossier sur ton PC, fais Ctrl+V et lance la copie.\r\n\r\n"+
      "Consulte LIRE.TXT dans le lecteur VOYANT pour les étapes détaillées.",
      "Témoin TEAMS_BRIA • Copie manuelle", F.MessageBoxButtons.OK, F.MessageBoxIcon.Information);
     return 0;
    }
   }catch(IOException){}
   catch(UnauthorizedAccessException){}
  }
  bool first;
  using(var single=new Mutex(true,@"Local\VoyantSerieV7",out first)){
   if(!first){if(!args.Contains("--tray"))F.MessageBox.Show("Une version du voyant est déjà ouverte. Vérifie la zone près de l’horloge ou ferme la version précédente.","Voyant");return 1;}
   try{
    CreateUI();tray.Visible=true;
    try{SystemEvents.PowerModeChanged+=(s,e)=>{if(e.Mode==PowerModes.Suspend)sleep=true;if(e.Mode==PowerModes.Resume){lastTeams=lastBria=lastUI=lastSlim=0;slim=false;sleep=false;}};}catch{}
    Start(PollLog);Start(PollUI);Start(PollSlim);Task.Run((Func<Task>)Bria);Start(Decide);
    transport=new Thread(SerialLoop){IsBackground=true};transport.Start();
    using(var clock=new F.Timer{Interval=160}){
     clock.Tick+=(s,e)=>UpdateUI();clock.Start();
     if(!args.Contains("--tray"))Reveal();
     F.Application.Run();
    }
   }catch(Exception e){F.MessageBox.Show(e.GetBaseException().Message,"Démarrage du voyant");return 2;}
   finally{
    stop=true;
    if(tray!=null){tray.Visible=false;tray.Dispose();}
    if(transport!=null&&transport.IsAlive)transport.Join(1800);
    if(statusForm!=null)statusForm.Dispose();
    foreach(var i in lamps)if(i!=null)i.Dispose();
   }
  }
  return 0;
 }
}
