using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using Siemens.Engineering;
using Siemens.Engineering.Compiler;
using Siemens.Engineering.HW;
using Siemens.Engineering.HW.Features;
using Siemens.Engineering.SW;
using Siemens.Engineering.SW.Blocks;
using Siemens.Engineering.SW.Types;

namespace TiaWincc {
static class Boot {
 public static string ApiPath;
 [STAThread] static void Main(string[] args){
  try{string root=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),@"Siemens\Automation\Portal V21\PublicAPI\V21");ApiPath=Directory.Exists(Path.Combine(root,"net48"))?Path.Combine(root,"net48"):root;
   AppDomain.CurrentDomain.AssemblyResolve+=(s,e)=>{string p=Path.Combine(ApiPath,new AssemblyName(e.Name).Name+".dll");return File.Exists(p)?Assembly.LoadFrom(p):null;};
   if(args.Length>=1&&args[0]=="--self-test-hmi"){Tests.RunHmi(args.Length>1?args[1]:null);return;}
   if(args.Length>0&&args[0]=="--self-test"){Tests.Run(args.Length>1?args[1]:null);return;}
   if(args.Length==5&&args[0]=="--update-xml"){var dbs=Directory.GetFiles(args[2],"*.xml").Select(p=>ConvertTags.Parse(p,"XML")).ToList();var report=ConvertTags.Update(args[1],args[3],args[4],dbs);File.WriteAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"update_test_result.txt"),report);return;}
   if(args.Length==6&&args[0]=="--convert-xml"){Directory.CreateDirectory(args[5]);var dbs=Directory.GetFiles(args[2],"*.xml").Select(p=>ConvertTags.Parse(p,"XML")).ToList();var report=ConvertTags.Generate(args[1],Path.Combine(args[5],"WinCC_Tags_Import.xlsx"),args[3],args[4],dbs);File.WriteAllLines(Path.Combine(args[5],"DB_Tag_Raporu.csv"),report,new UTF8Encoding(true));return;}
   if(args.Length>0&&args[0]=="--preview"){Preview(args.Length>1?int.Parse(args[1]):0);return;}
   Run();
  }catch(Exception e){File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"startup_error.txt"),e.ToString());if(args.Length>0&&(args[0].StartsWith("--self-test")||args[0]=="--convert-xml"||args[0]=="--update-xml")){Environment.Exit(1);return;}MessageBox.Show(e.Message,"PLCForge",MessageBoxButtons.OK,MessageBoxIcon.Error);}
 }
 [MethodImpl(MethodImplOptions.NoInlining)] static void Run(){Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);Application.Run(new MainForm());}
 [MethodImpl(MethodImplOptions.NoInlining)] static void Preview(int tab){Application.EnableVisualStyles();using(var f=new MainForm()){f.ShowInTaskbar=false;f.Opacity=0;f.Show();Func<Control,IEnumerable<Control>> all=null;all=c=>c.Controls.Cast<Control>().SelectMany(x=>new[]{x}.Concat(all(x)));foreach(var t in all(f).OfType<TabControl>())t.SelectedIndex=tab;f.PerformLayout();f.Update();using(var b=new Bitmap(f.Width,f.Height)){f.DrawToBitmap(b,new Rectangle(0,0,f.Width,f.Height));b.Save(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"ui_preview.png"));}f.Close();}}
}
public class BlockRef {public PlcBlock Block;public string Plc,Name,Layout,Kind,PlcName,Folder;public int Number;public bool Consistent=true;public override string ToString(){return Plc+"  |  DB"+Number+"  |  "+Name+"  |  "+Kind+"  |  "+Layout;}}
public class MainForm:Form {
 TextBox projectPath=new TextBox(),templatePath=new TextBox(),hmiPath=new TextBox(),prefix=new TextBox(),log=new TextBox(),weintekPlc=new TextBox{Text="Siemens S7-1200/S7-1500"},weintekAlarmPath=new TextBox(),weintekLogPath=new TextBox();
 CheckBox weintekPush=new CheckBox{Text="Push notification",Checked=true,AutoSize=true};
 Button produce=new Button(),hmiProduce=new Button(),weintekProduce=new Button(),weintekLogProduce=new Button();ComboBox plcs=new ComboBox(),connections=new ComboBox();
 ListView blocks=new ListView{View=System.Windows.Forms.View.Details,CheckBoxes=true,FullRowSelect=true,HeaderStyle=ColumnHeaderStyle.Nonclickable,Dock=DockStyle.Fill,HideSelection=false};
 FlowLayoutPanel kinds=new FlowLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,WrapContents=true,Margin=new Padding(0,2,0,2)};
 CheckBox winccNew=new CheckBox{Text="Save as new Excel (template unchanged)",Checked=true,AutoSize=true},hmiNew=new CheckBox{Text="Save as new Excel (selected file unchanged)",Checked=true,AutoSize=true},weintekNew=new CheckBox{Text="Save as new Excel (selected files unchanged)",Checked=true,AutoSize=true};
 readonly ToolTip tip=new ToolTip{AutoPopDelay=20000};
 TiaPortal tia;Project project;bool owned;string projectCopy;List<BlockRef> refs=new List<BlockRef>();
 Dictionary<string,PlcSoftware> software=new Dictionary<string,PlcSoftware>();bool busy;readonly StaWorker sta=new StaWorker();bool closing;
 LinkLabel update=new LinkLabel{AutoSize=true,Visible=false,Dock=DockStyle.Left};
 ProgressBar progress=new ProgressBar{Dock=DockStyle.Fill,Visible=false,Style=ProgressBarStyle.Marquee,MarqueeAnimationSpeed=30};
 Label percent=new Label{Dock=DockStyle.Right,Width=110,TextAlign=ContentAlignment.MiddleLeft,ForeColor=Accent};
 const string Repo="ilkcantanriverdi/plcforge";
 static readonly Color Accent=Color.FromArgb(10,110,115);
 static readonly string Ver=Assembly.GetExecutingAssembly().GetName().Version.ToString(3);
 static Stream Res(string name){return Assembly.GetExecutingAssembly().GetManifestResourceStream("TiaWincc."+name);}
 static void Primary(Button b){b.FlatStyle=FlatStyle.Flat;b.FlatAppearance.BorderSize=0;b.BackColor=Accent;b.ForeColor=Color.White;b.Font=new Font("Segoe UI Semibold",10);b.Cursor=Cursors.Hand;}
 Control Header(){var h=new Panel{Dock=DockStyle.Top,Height=88,BackColor=Color.FromArgb(6,58,72),Padding=new Padding(24,14,24,14)};Color soft=Color.FromArgb(175,222,222);
  var text=new Panel{Dock=DockStyle.Fill};text.Controls.Add(new Label{Text="WinCC 8.1 tags  ·  Siemens HMI alarms  ·  Weintek alarms + data logs  ·  TIA Portal V14 – V21",Dock=DockStyle.Top,Height=24,ForeColor=soft});text.Controls.Add(new Label{Text="PLCForge",Dock=DockStyle.Top,Height=34,ForeColor=Color.White,Font=new Font("Segoe UI Semibold",17)});
  h.Controls.Add(text);h.Controls.Add(new Label{Text="Developed by I.T\r\nVersion "+Ver,Dock=DockStyle.Right,Width=200,TextAlign=ContentAlignment.MiddleRight,ForeColor=soft});
  h.Controls.Add(new Panel{Dock=DockStyle.Left,Width=16});var logo=Res("IT_logo.png");h.Controls.Add(new PictureBox{Dock=DockStyle.Left,Width=60,SizeMode=PictureBoxSizeMode.Zoom,Image=logo==null?null:Image.FromStream(logo)});return h;}
 public MainForm(){Text="I.T  ·  PLCForge  v"+Ver;ClientSize=new Size(1050,900);MinimumSize=new Size(880,760);Font=new Font("Segoe UI",10);BackColor=Color.FromArgb(242,246,249);StartPosition=FormStartPosition.CenterScreen;var ico=Res("IT.ico");if(ico!=null)Icon=new Icon(ico);
  var panel=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(24,16,24,12),ColumnCount=3,RowCount=7};Columns(panel);Controls.Add(panel);Controls.Add(Header());
  AddRow(panel,0,"TIA project",projectPath,"Open project…",()=>{if(Pick(projectPath,"TIA project (*.ap14 – *.ap21)|*.ap1?;*.ap2?"))Scan();});
  tip.SetToolTip(projectPath,"Attaches to TIA if the project is already open, otherwise opens it in the background.\r\nOlder versions are upgraded in a temporary copy; the original project is never changed.");
  plcs.DropDownStyle=ComboBoxStyle.DropDownList;plcs.Dock=DockStyle.Fill;plcs.SelectedIndexChanged+=(s,e)=>{var first=plcs.SelectedItem==null?null:refs.FirstOrDefault(b=>b.Plc==plcs.SelectedItem.ToString());if(first!=null&&!string.IsNullOrEmpty(first.PlcName))weintekPlc.Text=first.PlcName;int bad=first==null?0:refs.Count(b=>b.Plc==first.Plc&&!b.Consistent);if(bad>0)Write(bad+" DBs of "+first.Plc+" are not compiled (red in the table). PLCForge compiles them before export; if TIA reports errors, open the project in TIA, fix and compile it first.");FillKinds();};panel.Controls.Add(Caption("PLC"),0,1);panel.Controls.Add(plcs,1,1);
  var select=new Button{Text="Select all / none",Dock=DockStyle.Fill};select.Click+=(s,e)=>{if(busy)return;var items=blocks.Items.Cast<ListViewItem>().ToList();bool yes=items.Any(i=>!i.Checked);blocks.BeginUpdate();foreach(var i in items)i.Checked=yes;blocks.EndUpdate();};panel.Controls.Add(select,2,1);
  panel.Controls.Add(Caption("DB types"),0,2);panel.Controls.Add(kinds,1,2);panel.SetColumnSpan(kinds,2);
  foreach(var c in new[]{Tuple.Create("DB",80),Tuple.Create("Name",300),Tuple.Create("Type",190),Tuple.Create("Folder",220),Tuple.Create("Layout",110),Tuple.Create("Compiled",90)})blocks.Columns.Add(c.Item1,c.Item2);
  panel.Controls.Add(blocks,0,3);panel.SetColumnSpan(blocks,3);
  var tabs=new TabControl{Dock=DockStyle.Fill,Margin=new Padding(0,10,0,6)};panel.Controls.Add(tabs,0,4);panel.SetColumnSpan(tabs,3);
  var wincc=Page(tabs,"WinCC 8.1");
  AddRow(wincc,0,"Template Excel",templatePath,"Browse…",()=>{if(Pick(templatePath,"WinCC tag export|*.xlsx"))LoadConnections();});
  tip.SetToolTip(templatePath,"Tag export from WinCC Configuration Studio. Connections and structure types are read from it.\r\nDBs already present at the same connection + DB address are skipped.");
  connections.DropDownStyle=ComboBoxStyle.DropDownList;connections.Dock=DockStyle.Fill;connections.SelectedIndexChanged+=(s,e)=>{if(connections.SelectedItem!=null)prefix.Text=connections.SelectedItem.ToString();};wincc.Controls.Add(Caption("Connection"),0,1);wincc.Controls.Add(connections,1,1);
  prefix.Dock=DockStyle.Fill;wincc.Controls.Add(Caption("Tag prefix"),0,2);wincc.Controls.Add(prefix,1,2);tip.SetToolTip(prefix,"Example: LINE04 → LINE04Ph1 for DB ph1DB");
  produce.Text="Generate WinCC tags";produce.Dock=DockStyle.Fill;produce.Click+=(s,e)=>Produce();wincc.Controls.Add(winccNew,0,3);wincc.SetColumnSpan(winccNew,2);wincc.Controls.Add(produce,2,3);
  var hmi=Page(tabs,"Siemens HMI");
  AddRow(hmi,0,"Existing alarms",hmiPath,"Browse…",()=>{Pick(hmiPath,"TIA HMI alarm export|*.xlsx");UpdateButtons();});
  tip.SetToolTip(hmiPath,"Optional: Discrete alarms export from TIA. Existing tag + bit pairs are skipped and IDs continue.\r\nLeave empty to create a new file. Trigger tag: <DB>_alarm / <DB>_status (must exist in the HMI).");
  hmiNew.CheckedChanged+=(s,e)=>UpdateButtons();
  hmiProduce.Text="Generate HMI alarms";hmiProduce.Dock=DockStyle.Fill;hmiProduce.Click+=(s,e)=>ProduceHmi();hmi.Controls.Add(hmiNew,0,1);hmi.SetColumnSpan(hmiNew,2);hmi.Controls.Add(hmiProduce,2,1);
  tip.SetToolTip(hmiProduce,"Analog, DigitalStatus, ControlFlex(Vfd) and Maintanence DBs. Import the file in TIA: Discrete alarms > Import.");
  var wt=Page(tabs,"Weintek EasyBuilder Pro");
  weintekPlc.Dock=DockStyle.Fill;weintekPlc.Margin=new Padding(3,6,3,6);wt.Controls.Add(Caption("EBPro PLC name"),0,0);wt.Controls.Add(weintekPlc,1,0);tip.SetToolTip(weintekPlc,"Device name of the PLC in EasyBuilder Pro. Filled from the selected TIA PLC name; edit if it differs.");
  // Cancelling the dialog clears the field (no existing file = new file).
  AddRow(wt,1,"Existing alarms",weintekAlarmPath,"Browse…",()=>{if(!Pick(weintekAlarmPath,"Weintek alarm export|*.xls;*.xlsx"))weintekAlarmPath.Text="";UpdateButtons();});
  AddRow(wt,2,"Existing data log",weintekLogPath,"Browse…",()=>{if(!Pick(weintekLogPath,"Weintek data log export|*.xlsx"))weintekLogPath.Text="";UpdateButtons();});
  tip.SetToolTip(weintekAlarmPath,"Optional: Event (Alarm) Log exported from EBPro. Its alarms are kept, only missing ones are added.\r\nCancel the Browse dialog to clear.");
  tip.SetToolTip(weintekLogPath,"Optional: Data Sampling export from EBPro. Its data logs are kept, only missing ones are added.\r\nCancel the Browse dialog to clear.");
  wt.Controls.Add(weintekPush,0,3);wt.Controls.Add(weintekNew,0,4);wt.SetColumnSpan(weintekNew,2);weintekNew.CheckedChanged+=(s,e)=>UpdateButtons();tip.SetToolTip(weintekNew,"Unticked: the selected existing file is updated in place (previous version kept as .bak).");tip.SetToolTip(weintekPush,"Sets the Push Notification column of the generated alarms.");
  weintekProduce.Text="Generate alarms";weintekProduce.Dock=DockStyle.Fill;weintekProduce.Click+=(s,e)=>ProduceWeintek();wt.Controls.Add(weintekProduce,1,3);weintekProduce.Anchor=AnchorStyles.Right;weintekProduce.Dock=DockStyle.Right;weintekProduce.Width=220;
  weintekLogProduce.Text="Generate data log";weintekLogProduce.Dock=DockStyle.Fill;weintekLogProduce.Click+=(s,e)=>ProduceWeintekLog();wt.Controls.Add(weintekLogProduce,2,3);
  tip.SetToolTip(weintekLogProduce,"Data Sampling .xlsx for Analog DBs: reads <DB>.value (32-bit Float) every 600000 ms, history on USB disk.\r\nNeeds a Standard (non-optimized) DB. TIA tags must already be imported into EBPro.");
  tip.SetToolTip(weintekProduce,"Event (Alarm) Log .xls. Members: atRed · fault.trip/feedBack · fault.sensorFault/HH/H/L/LL/constantValue.\r\nTag path <PLC>.Blocks.<folders>.<DB>.<member>; DBnBit address needs a Standard (non-optimized) DB.\r\nTIA tags must already be imported into EBPro.");
  log.Multiline=true;log.ReadOnly=true;log.ScrollBars=ScrollBars.Vertical;log.Dock=DockStyle.Fill;log.BackColor=Color.White;panel.Controls.Add(log,0,5);panel.SetColumnSpan(log,3);
  tip.SetToolTip(log,"Uncompiled DBs are compiled in TIA before export. Nothing is downloaded to the PLC and the TIA project is never saved.");
  Primary(produce);Primary(hmiProduce);Primary(weintekProduce);Primary(weintekLogProduce);UpdateButtons();
  panel.Controls.Add(new Label{Text="© I.T  ·  v"+Ver,AutoSize=true,Anchor=AnchorStyles.Right,ForeColor=Accent,Margin=new Padding(0,6,0,0)},2,6);var foot=new Panel{Dock=DockStyle.Fill,Height=22,Margin=new Padding(0,6,0,0)};foot.Controls.Add(progress);foot.Controls.Add(percent);foot.Controls.Add(update);panel.Controls.Add(foot,0,6);panel.SetColumnSpan(foot,2);
  update.LinkClicked+=(s,e)=>System.Diagnostics.Process.Start("https://github.com/"+Repo+"/releases/latest");
  panel.RowStyles.Clear();for(int i=0;i<7;i++)panel.RowStyles.Add(i==3?new RowStyle(SizeType.Percent,60):i==5?new RowStyle(SizeType.Percent,40):i==4?new RowStyle(SizeType.Absolute,250):new RowStyle(SizeType.AutoSize));
  FormClosing+=(s,e)=>{
   if(closing)return;
   if(busy){e.Cancel=true;return;}
   if(tia==null){closing=true;sta.Complete();return;}
   e.Cancel=true;busy=true;
   sta.Post(()=>{try{sta.VerifyAccess();if(project!=null&&owned)project.Close();if(tia!=null)tia.Dispose();DeleteCopy();}
    catch(Exception ex){try{File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"close_error.txt"),ex.ToString());}catch{}}
    finally{sta.Complete();BeginInvoke(new Action(()=>{closing=true;Close();}));}});
  };
  Shown+=(s,e)=>{Write("Open a TIA project (.ap14 … .ap21) to start.");CheckUpdate();};
 }
 // Asks GitHub for the latest release tag; any failure (offline, proxy, rate limit) is ignored.
 void CheckUpdate(){new Thread(()=>{try{ServicePointManager.SecurityProtocol|=SecurityProtocolType.Tls12;
  using(var w=new WebClient()){w.Headers[HttpRequestHeader.UserAgent]="PLCForge";var m=Regex.Match(w.DownloadString("https://api.github.com/repos/"+Repo+"/releases/latest"),@"""tag_name""\s*:\s*""v?([0-9.]+)""");
   Version latest;if(m.Success&&Version.TryParse(m.Groups[1].Value,out latest)&&latest>Assembly.GetExecutingAssembly().GetName().Version)
    BeginInvoke(new Action(()=>{update.Text="Update available: v"+m.Groups[1].Value+" — download";update.Visible=true;}));}}catch{}}){IsBackground=true}.Start();}
 static Label Caption(string text){return new Label{Text=text,AutoSize=true,Margin=new Padding(0,10,0,8)};}
 static void Columns(TableLayoutPanel p){p.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,170));p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));p.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,200));}
 static TableLayoutPanel Page(TabControl tabs,string name){var p=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(10,8,10,4),ColumnCount=3};Columns(p);var page=new TabPage(name){UseVisualStyleBackColor=false,BackColor=Color.White};page.Controls.Add(p);tabs.TabPages.Add(page);return p;}
 void UpdateButtons(){produce.Enabled=!busy&&refs.Count>0&&connections.Items.Count>0;hmiProduce.Enabled=!busy&&refs.Count>0&&(hmiNew.Checked||File.Exists(hmiPath.Text));weintekProduce.Enabled=!busy&&refs.Count>0&&(weintekNew.Checked||File.Exists(weintekAlarmPath.Text));weintekLogProduce.Enabled=!busy&&refs.Count>0&&(weintekNew.Checked||File.Exists(weintekLogPath.Text));}
 List<BlockRef> Selected(){return blocks.CheckedItems.Cast<ListViewItem>().Select(i=>(BlockRef)i.Tag).ToList();}
 // Type list is rebuilt per PLC; ticking types filters the DB table.
 void FillKinds(){kinds.Controls.Clear();if(plcs.SelectedItem!=null)foreach(var g in refs.Where(b=>b.Plc==plcs.SelectedItem.ToString()).GroupBy(b=>b.Kind).OrderBy(g=>g.Key)){var c=new CheckBox{Text=g.Key+" ("+g.Count()+")",Tag=g.Key,Checked=false,AutoSize=true,Margin=new Padding(3,3,14,3)};c.CheckedChanged+=(s,e)=>FillBlocks();kinds.Controls.Add(c);}FillBlocks();}
 string AskSave(string name,params string[] sources){using(var d=new SaveFileDialog{Filter="Excel|*.xlsx",FileName=name,OverwritePrompt=true}){if(d.ShowDialog(this)!=DialogResult.OK)return null;
  if(sources.Any(s=>!string.IsNullOrEmpty(s)&&string.Equals(Path.GetFullPath(s),Path.GetFullPath(d.FileName),StringComparison.OrdinalIgnoreCase))){Write("The output cannot be the source file. Choose another name.");return null;}return d.FileName;}}
 void AddRow(TableLayoutPanel p,int row,string label,TextBox box,string button,Action action){p.Controls.Add(Caption(label),0,row);box.Dock=DockStyle.Fill;box.ReadOnly=true;box.Margin=new Padding(3,6,3,6);p.Controls.Add(box,1,row);var b=new Button{Text=button,Dock=DockStyle.Fill};b.Click+=(s,e)=>{if(!busy)action();};p.Controls.Add(b,2,row);}
 bool Pick(TextBox box,string filter){using(var d=new OpenFileDialog{Filter=filter,CheckFileExists=true}){if(d.ShowDialog(this)!=DialogResult.OK)return false;box.Text=d.FileName;return true;}}
 void Write(string s){if(InvokeRequired){BeginInvoke(new Action<string>(Write),s);return;}string line=DateTime.Now.ToString("HH:mm:ss")+"  "+s+Environment.NewLine;log.AppendText(line);try{File.AppendAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"PLCForge_log.txt"),line);}catch{}}
 // total 0 = unknown length (marquee); otherwise percentage.
 void Progress(int done,int total){if(InvokeRequired){BeginInvoke(new Action<int,int>(Progress),done,total);return;}progress.Visible=true;if(total<=0){progress.Style=ProgressBarStyle.Marquee;percent.Text="Working…";}else{progress.Style=ProgressBarStyle.Continuous;progress.Maximum=total;progress.Value=Math.Min(done,total);percent.Text=(done*100/total)+"%  ("+done+"/"+total+")";}}
 void Work(Action action){
  busy=true;Progress(0,0);UpdateButtons();plcs.Enabled=false;connections.Enabled=false;prefix.Enabled=false;blocks.Enabled=false;kinds.Enabled=false;
  sta.Post(()=>{try{sta.VerifyAccess();action();}
   catch(Exception e){Write("ERROR: "+e.Message);if(e.Message.IndexOf("security",StringComparison.OrdinalIgnoreCase)>=0)Write("Check that your Windows user is in the 'Siemens TIA Openness' group.");File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"last_error.txt"),e.ToString());}
   finally{BeginInvoke(new Action(()=>{busy=false;progress.Visible=false;percent.Text="";UpdateButtons();plcs.Enabled=true;connections.Enabled=true;prefix.Enabled=true;blocks.Enabled=true;kinds.Enabled=true;}));}
  });
 }
 void CloseTia(){if(project!=null&&owned)project.Close();if(tia!=null)tia.Dispose();DeleteCopy();project=null;tia=null;}
 void Scan(){if(!File.Exists(projectPath.Text)||!Regex.IsMatch(Path.GetExtension(projectPath.Text),@"^\.ap\d{2}$",RegexOptions.IgnoreCase)){Write("Select a TIA project (.apXX).");return;}string path=Path.GetFullPath(projectPath.Text);Work(()=>{
  if(tia!=null){Write("Closing the current project…");CloseTia();BeginInvoke(new Action(()=>plcs.Items.Clear()));}Write("Opening "+path);
  var processes=TiaPortal.GetProcesses();var matching=processes.Where(p=>p.ProjectPath!=null&&string.Equals(Path.GetFullPath(p.ProjectPath.FullName),path,StringComparison.OrdinalIgnoreCase)).ToList();
  if(matching.Count>1)throw new Exception("The project is open in more than one TIA instance. Close one.");
  if(matching.Count==1){tia=matching[0].Attach();project=tia.Projects.FirstOrDefault();owned=false;Write("Attached to the running TIA instance.");}else{tia=new TiaPortal(TiaPortalMode.WithoutUserInterface);owned=true;
   if(string.Equals(Path.GetExtension(path),".ap21",StringComparison.OrdinalIgnoreCase)){project=tia.Projects.Open(new FileInfo(path));Write("Project opened offline.");}
   else{// Upgrading cannot be undone: upgrade a copy in the Windows temp folder, never the original.
    projectCopy=Path.Combine(Path.GetTempPath(),"TiaWincc_proj_"+Guid.NewGuid().ToString("N"));Write("Copying "+Path.GetExtension(path)+" project to a temporary folder…");CopyDir(Path.GetDirectoryName(path),projectCopy);
    Write("Upgrading the copy to V21 (may take a few minutes). The original is not changed.");project=tia.Projects.OpenWithUpgrade(new FileInfo(Path.Combine(projectCopy,Path.GetFileName(path))));Write("Upgraded copy opened offline.");}}
  if(project==null)throw new Exception("The project could not be opened.");software.Clear();refs.Clear();WalkDevices(project.Devices);WalkDevices(project.UngroupedDevicesGroup.Devices);foreach(var g in project.DeviceGroups)WalkGroup(g);
  foreach(var pair in software)WalkBlocks(pair.Value.BlockGroup,pair.Key,pair.Value.Name,"");
  Write(refs.Count+" DBs found in "+software.Count+" PLCs.");BeginInvoke(new Action(()=>{plcs.Items.Clear();foreach(var p in software.Keys)plcs.Items.Add(p);if(plcs.Items.Count>0)plcs.SelectedIndex=0;}));
 });}
 void WalkDevices(IEnumerable<Device> devices){foreach(var d in devices)foreach(var i in d.DeviceItems)WalkItem(i,d.Name);}
 void WalkGroup(DeviceUserGroup g){WalkDevices(g.Devices);foreach(var n in g.Groups)WalkGroup(n);}
 void WalkItem(DeviceItem item,string path){var container=item.GetService<SoftwareContainer>();var sw=container==null?null:container.Software as PlcSoftware;if(sw!=null){string name=path+" / "+item.Name;int suffix=2;while(software.ContainsKey(name)&&software[name]!=sw)name=path+" / "+item.Name+" #"+suffix++;if(!software.ContainsValue(sw))software[name]=sw;}foreach(var child in item.DeviceItems)WalkItem(child,path);}
 // folder: TIA block folder path (used in Weintek tag paths), e.g. "DB.digital".
 void WalkBlocks(PlcBlockGroup g,string plc,string plcName,string folder){foreach(var b in g.Blocks)if(b.ProgrammingLanguage.ToString()=="DB"){var inst=b as InstanceDB;refs.Add(new BlockRef{Plc=plc,PlcName=plcName,Folder=folder,Block=b,Name=b.Name,Number=b.Number,Consistent=b.IsConsistent,Layout=b.MemoryLayout.ToString(),Kind=inst!=null&&!string.IsNullOrEmpty(inst.InstanceOfName)?inst.InstanceOfName:b is ArrayDB?"Array DB":"Global DB"});}foreach(var n in g.Groups)WalkBlocks(n,plc,plcName,folder.Length==0?n.Name:folder+"."+n.Name);}
 void FillBlocks(){blocks.BeginUpdate();blocks.Items.Clear();if(plcs.SelectedItem!=null){var on=new HashSet<string>(kinds.Controls.OfType<CheckBox>().Where(c=>c.Checked).Select(c=>(string)c.Tag));foreach(var b in refs.Where(b=>b.Plc==plcs.SelectedItem.ToString()&&on.Contains(b.Kind)).OrderBy(b=>b.Number))blocks.Items.Add(new ListViewItem(new[]{"DB"+b.Number,b.Name,b.Kind,b.Folder,b.Layout,b.Consistent?"Yes":"No"}){Checked=true,Tag=b,ForeColor=b.Consistent?SystemColors.WindowText:Color.Firebrick});}blocks.EndUpdate();}
 void LoadConnections(){try{var b=new Book(templatePath.Text);connections.Items.Clear();foreach(var c in b.Rows("Connections")){string name=Book.Get(c,"Name");if(!string.IsNullOrEmpty(name)&&name!="Internal tags")connections.Items.Add(name);}if(connections.Items.Count>0)connections.SelectedIndex=0;UpdateButtons();Write(connections.Items.Count+" WinCC connections read.");}catch(Exception e){Write("Template error: "+e.Message);}}
 void Produce(){var selected=Selected();if(selected.Count==0||connections.SelectedItem==null){Write("Select DBs and a WinCC connection.");return;}string template=templatePath.Text,connection=connections.SelectedItem.ToString(),tagPrefix=prefix.Text.Trim();bool asNew=winccNew.Checked;
  string output=asNew?AskSave("WinCC_Tags_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+".xlsx",template):template;if(output==null)return;
  Work(()=>WithExports(selected,data=>{if(asNew)Done(ConvertTags.SaveNew(output,stage=>ConvertTags.Generate(template,stage,connection,tagPrefix,data)),output,"new structures","No new tags",true);else Done(ConvertTags.Update(template,connection,tagPrefix,data),template,"new structures","No new tags",false);}));}
 void ProduceHmi(){var selected=Selected();bool asNew=hmiNew.Checked;string file=File.Exists(hmiPath.Text)?hmiPath.Text:null;
  if(selected.Count==0||!asNew&&file==null){Write("Select DBs"+(asNew?"":" and the HMI alarm Excel to update")+".");return;}
  string output=asNew?AskSave("HMIAlarms_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+".xlsx",file):file;if(output==null)return;
  Work(()=>WithExports(selected,data=>{
   if(!asNew){Done(ConvertTags.Replace(file,stage=>HmiAlarms.Generate(file,stage,data)),file,"DBs with new alarms","No new alarms",false);return;}
   string empty=file==null?Path.Combine(Path.GetTempPath(),"TiaWincc_hmi_"+Guid.NewGuid().ToString("N")+".xlsx"):null;
   try{if(empty!=null)HmiAlarms.CreateEmpty(empty);string source=file??empty;Done(ConvertTags.SaveNew(output,stage=>HmiAlarms.Generate(source,stage,data)),output,"DBs with new alarms","No new alarms",true);}
   finally{if(empty!=null&&File.Exists(empty))File.Delete(empty);}}));}
 void ProduceWeintek(){var selected=Selected();string plc=weintekPlc.Text.Trim();if(selected.Count==0||plc.Length==0){Write("Select DBs and enter the EBPro PLC name.");return;}
  string existing=File.Exists(weintekAlarmPath.Text)?weintekAlarmPath.Text:null;bool push=weintekPush.Checked,asNew=weintekNew.Checked;
  if(!asNew&&existing==null){Write("Select the Weintek alarm file to update.");return;}
  // The writer produces BIFF .xls only; renaming that to .xlsx would break the file.
  if(!asNew&&!existing.EndsWith(".xls",StringComparison.OrdinalIgnoreCase)){Write("Only .xls alarm files can be updated in place. Tick 'Save as new Excel'.");return;}
  string output=asNew?SaveAs("Weintek Event (Alarm) Log|*.xls","weintekAlarm_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+".xls",existing):existing;if(output==null)return;
  Work(()=>WithExports(selected,data=>Done(asNew?ConvertTags.SaveNew(output,stage=>WeintekAlarms.Generate(stage,plc,data,existing,push)):ConvertTags.Replace(existing,stage=>WeintekAlarms.Generate(stage,plc,data,existing,push)),output,"DBs with new alarms","No new alarms",asNew)));}
 void ProduceWeintekLog(){var selected=Selected();string plc=weintekPlc.Text.Trim();if(selected.Count==0||plc.Length==0){Write("Select Analog DBs and enter the EBPro PLC name.");return;}
  string existing=File.Exists(weintekLogPath.Text)?weintekLogPath.Text:null;bool asNew=weintekNew.Checked;
  if(!asNew&&existing==null){Write("Select the Weintek data log file to update.");return;}
  string output=asNew?SaveAs("Weintek Data Sampling|*.xlsx","weintekDataLog_"+DateTime.Now.ToString("yyyyMMdd_HHmm")+".xlsx",existing):existing;if(output==null)return;
  Work(()=>WithExports(selected,data=>Done(asNew?ConvertTags.SaveNew(output,stage=>WeintekDataLog.Generate(stage,plc,data,existing)):ConvertTags.Replace(existing,stage=>WeintekDataLog.Generate(stage,plc,data,existing)),output,"DBs with new data logs","No new data logs",asNew)));}
 string SaveAs(string filter,string name,string source){using(var d=new SaveFileDialog{Filter=filter,FileName=name,OverwritePrompt=true}){if(d.ShowDialog(this)!=DialogResult.OK)return null;
  if(source!=null&&string.Equals(Path.GetFullPath(source),Path.GetFullPath(d.FileName),StringComparison.OrdinalIgnoreCase)){Write("The output cannot be the existing file. Choose another name.");return null;}return d.FileName;}}
 void Done(List<string> report,string file,string addedText,string noneText,bool asNew){foreach(var line in report.Skip(1))Write(line);
  int added=report.Count(r=>r.Contains(";ADD;")),held=report.Count(r=>r.Contains(";HELD;")),skipped=report.Count(r=>r.Contains(";SKIP;"));string status=asNew?"New file created":added==0?noneText:"Selected Excel updated";
  BeginInvoke(new Action(()=>MessageBox.Show(this,status+".\r\n"+added+" "+addedText+", "+skipped+" already present, "+held+" not matched.\r\n"+file+(!asNew&&added>0?"\r\nPrevious version: "+file+".bak":"")+"\r\nDetails are in the log.",status,MessageBoxButtons.OK,held>0?MessageBoxIcon.Warning:MessageBoxIcon.Information)));}
 void Report(CompilerResult r){Write("Compile result: "+r.State+", "+r.ErrorCount+" errors, "+r.WarningCount+" warnings.");if(r.ErrorCount==0)return;var errors=new List<string>();Collect(r.Messages,errors);foreach(var e in errors.Take(10))Write("  "+e);if(errors.Count>10)Write("  … "+(errors.Count-10)+" more in TIA.");}
 static void Collect(IEnumerable<CompilerResultMessage> messages,List<string> errors){foreach(var m in messages){if(m.State==CompilerResultState.Error&&m.Messages.Count==0)errors.Add((string.IsNullOrEmpty(m.Path)?"":m.Path+": ")+m.Description);Collect(m.Messages,errors);}}
 void WithExports(List<BlockRef> selected,Action<List<DbInfo>> use){
  string scratch=Path.Combine(Path.GetTempPath(),"TiaWincc_"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(scratch);
  try{var data=new List<DbInfo>();int k=0;
   foreach(var plc in selected.Where(b=>!b.Block.IsConsistent).Select(b=>b.Plc).Distinct().ToList()){Write("Compiling "+plc+" (uncompiled DBs cannot be exported)…");var r=software[plc].GetService<ICompilable>().Compile();Report(r);
    if(r.ErrorCount>0&&selected.Any(x=>x.Plc==plc&&!x.Block.IsConsistent)){string msg=plc+" has "+r.ErrorCount+" compile errors in TIA, so its DBs cannot be read.\r\n\r\nOpen the project in TIA Portal, fix the errors and compile the PLC (Compile > Software), then try again.\r\nThe first errors are listed in the log.";Write("Stopped: "+plc+" must compile without errors first. No file was created.");BeginInvoke(new Action(()=>MessageBox.Show(this,msg,"Compile errors in TIA",MessageBoxButtons.OK,MessageBoxIcon.Warning)));return;}}
   foreach(var b in selected){Progress(k,selected.Count);k++;string p=Path.Combine(scratch,"DB"+b.Number+"_"+Safe(b.Name)+".xml");try{Write(k+"/"+selected.Count+" DB"+b.Number+" "+b.Name);try{b.Block.Export(new FileInfo(p),ExportOptions.WithDefaults|ExportOptions.WithReadOnly);}catch(Exception x){if(x.Message.IndexOf("nconsistent",StringComparison.Ordinal)<0)throw;var c=b.Block.GetService<ICompilable>();if(c==null)throw;Write("DB"+b.Number+" "+b.Name+" is inconsistent, compiling the block…");Report(c.Compile());b.Block.Export(new FileInfo(p),ExportOptions.WithDefaults|ExportOptions.WithReadOnly);}var info=ConvertTags.Parse(p,b.Plc);var inst=b.Block as InstanceDB;if(string.IsNullOrEmpty(info.InstanceOfName)&&inst!=null)info.InstanceOfName=inst.InstanceOfName;info.PlcName=b.PlcName;info.Folder=b.Folder;data.Add(info);}catch(Exception e){Write("Export failed: DB"+b.Number+" "+b.Name+": "+e.Message);data.Add(new DbInfo{Plc=b.Plc,PlcName=b.PlcName,Folder=b.Folder,Name=b.Name,Number=b.Number,Layout=b.Layout,InstanceOfName=b.Block is InstanceDB?b.Kind:null,Error="Export/read: "+e.Message});}}
   Progress(k,selected.Count);use(data);
  }finally{string resolved=Path.GetFullPath(scratch),tempRoot=Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar;if(resolved.StartsWith(tempRoot,StringComparison.OrdinalIgnoreCase)&&Path.GetFileName(resolved).StartsWith("TiaWincc_",StringComparison.Ordinal))Directory.Delete(resolved,true);}
 }
 void ExportTypes(PlcTypeGroup g,string dir,List<string> errors){foreach(var t in g.Types)try{t.Export(new FileInfo(Path.Combine(dir,Safe(t.Name)+".xml")),ExportOptions.WithDefaults|ExportOptions.WithReadOnly);}catch(Exception e){errors.Add(t.Name+": "+e.Message);}foreach(var n in g.Groups)ExportTypes(n,dir,errors);}
 static void CopyDir(string from,string to){Directory.CreateDirectory(to);foreach(var f in Directory.GetFiles(from))File.Copy(f,Path.Combine(to,Path.GetFileName(f)));foreach(var d in Directory.GetDirectories(from))CopyDir(d,Path.Combine(to,Path.GetFileName(d)));}
 void DeleteCopy(){if(projectCopy==null)return;string resolved=Path.GetFullPath(projectCopy),tempRoot=Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar;if(resolved.StartsWith(tempRoot,StringComparison.OrdinalIgnoreCase)&&Path.GetFileName(resolved).StartsWith("TiaWincc_proj_",StringComparison.Ordinal)&&Directory.Exists(resolved))Directory.Delete(resolved,true);projectCopy=null;}
 static string Safe(string s){foreach(char c in Path.GetInvalidFileNameChars())s=s.Replace(c,'_');return s;}
}
}
