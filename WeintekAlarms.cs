using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO.Compression;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Xml.Linq;

namespace TiaWincc {
// Weintek EasyBuilder Pro "Event (Alarm) Log" .xls exportu: her alarm bir Bool uye, kullanici tanimli (TIA) tag + mutlak DBnBit adresi.
public static class WeintekAlarms {
 // member path, text suffix, category (0 = error, 1 = warning), FB type (!X = all but X), kind. Bit = Bool member; Word = alarm while the word is > 0.
 static readonly string[][] Rules={
  new[]{"atRed","","0","!Analog"},
  new[]{"fault.trip","MP-CB Trip","0"},new[]{"fault.feedBack","Not Running","0"},new[]{"fault.workingTİmeFault","Working Time Fault","0"},new[]{"fault.workingTimeFault","Working Time Fault","0"},
  new[]{"alarm","Position Fault","0","Valve","word"},new[]{"washFaultStatus","Overwash Fault","0","Drum","word"},new[]{"alarm","Communication Fault","0","Jumo","word"},new[]{"status","Probe Change Time Expired","0","ProbeChange","word"},
  new[]{"fault.sensorFault","Sensor Fault","0"},new[]{"fault.HH","High High Level","0"},new[]{"fault.H","High Level","1"},new[]{"fault.L","Low Level","1"},new[]{"fault.LL","Low Low Level","0"},new[]{"fault.constantValue","Constant Value","0"}};
 public class Sheet {public string[] Version,Headers;public List<string[]> Rows=new List<string[]>();}
 public static Sheet Template(){using(var s=Assembly.GetExecutingAssembly().GetManifestResourceStream("TiaWincc.Weintek_Event_Sablon.tsv"))using(var r=new StreamReader(s,Encoding.UTF8)){var l=r.ReadToEnd().Split('\n');var t=new Sheet{Version=l[0].Split('\t'),Headers=l[1].Split('\t')};t.Rows.Add(l[2].Split('\t'));return t;}}
 // Uye yolu -> (tip, mutlak bit ofseti). Ic ice uyelerde ofset ust uyeden kucukse goreli kabul edilir.
 public static Dictionary<string,Tuple<string,int?>> Members(string xmlPath){var map=new Dictionary<string,Tuple<string,int?>>(StringComparer.OrdinalIgnoreCase);var d=XDocument.Load(xmlPath);
  var sections=d.Descendants().FirstOrDefault(x=>x.Name.LocalName=="Sections"&&x.Parent!=null&&x.Parent.Name.LocalName=="Interface");if(sections==null)return map;
  foreach(var s in sections.Elements().Where(x=>x.Name.LocalName=="Section"&&(string)x.Attribute("Name")!="Temp"&&(string)x.Attribute("Name")!="Constant"))Walk(s,"",null,map);return map;}
 static void Walk(XElement parent,string prefix,int? parentOffset,Dictionary<string,Tuple<string,int?>> map){
  foreach(var m in parent.Elements().Where(x=>x.Name.LocalName=="Member")){string name=prefix+(string)m.Attribute("Name");int? off=null;int v;
   var a=m.Elements().FirstOrDefault(x=>x.Name.LocalName=="AttributeList");var o=a==null?null:a.Elements().FirstOrDefault(x=>x.Name.LocalName=="IntegerAttribute"&&(string)x.Attribute("Name")=="Offset");if(o!=null&&int.TryParse(o.Value,out v))off=v;
   if(off!=null&&parentOffset!=null&&off<parentOffset)off+=parentOffset;
   map[name]=Tuple.Create(ConvertTags.Canon((string)m.Attribute("Datatype")),off);Walk(m,name+".",off,map);
   foreach(var ss in m.Elements().Where(x=>x.Name.LocalName=="Sections"))foreach(var s in ss.Elements())Walk(s,name+".",off,map);}}
 // Ornekten: DB no + 4 haneli byte + bit (DBnBit-4000611 = DB40, 61.1).
 public static string Address(int db,int bit){if(bit/8>9999)throw new Exception("Byte offset above 9999; no Weintek address.");return "DBnBit-"+db+(bit/8).ToString("D4")+(bit%8);}
 public static string WordAddress(int db,int bit){if(bit/8>9999)throw new Exception("Byte offset above 9999; no Weintek address.");return "DBn-"+db+(bit/8).ToString("D4");}
 // existing: optional EBPro alarm export (.xls/.xlsx); its rows are kept and alarms already in it are skipped.
 public static List<string> Generate(string output,string plcConnection,List<DbInfo> dbs,string existing=null,bool push=true){
  var t=Template();var row0=t.Rows[0];t.Rows.Clear();Func<string,int> col=h=>{int i=Array.IndexOf(t.Headers,h);if(i<0)throw new Exception("Weintek template is missing column: "+h);return i;};
  if(existing!=null){var old=SheetRead.Rows(existing);if(old.Count<2)throw new Exception("Existing Weintek file has no header rows.");
   Func<string[],string[]> trim=r=>r.Reverse().SkipWhile(string.IsNullOrEmpty).Reverse().ToArray();
   if(!trim(old[1]).SequenceEqual(trim(t.Headers)))throw new Exception("Existing Weintek file has different columns (other EBPro version?). Export it again from EBPro or leave the field empty.");
   t.Version=old[0];foreach(var r in old.Skip(2)){var a=new string[t.Headers.Length];Array.Copy(r,a,Math.Min(r.Length,a.Length));t.Rows.Add(a);}}
  var report=new List<string>{"PLC;DB;Name;Status;Detail"};var seen=new HashSet<string>(t.Rows.Select(r=>r[col("Device Type (Read)")]).Where(p=>!string.IsNullOrEmpty(p)),StringComparer.OrdinalIgnoreCase);int before=t.Rows.Count;
  foreach(var db in dbs){try{
    if(db.XmlPath==null)throw new Exception(db.Error??"No DB XML.");var members=Members(db.XmlPath);int n=0,skipped=0;var missing=new List<string>();
    string folder=string.IsNullOrEmpty(db.Folder)?"":db.Folder+".",b=HmiAlarms.Base(db.Name);
    foreach(var r in Rules){if(r.Length>3){bool not=r[3].StartsWith("!");if(string.Equals(not?r[3].Substring(1):r[3],db.InstanceOfName,StringComparison.OrdinalIgnoreCase)==not)continue;}bool word=r.Length>4&&r[4]=="word";
     Tuple<string,int?> m;string key=members.Keys.FirstOrDefault(k=>string.Equals(k,r[0],StringComparison.OrdinalIgnoreCase));if(key==null||!members.TryGetValue(key,out m))continue;
     if(word?m.Item1!="word"&&m.Item1!="uint"&&m.Item1!="int":m.Item1!="bool"){missing.Add(key+" is not "+(word?"16-bit":"Bool"));continue;}if(m.Item2==null){missing.Add(key+" has no absolute address (optimized DB?)");continue;}
     string path=(db.PlcName??"PLC_1")+".Blocks."+folder+db.Name+"."+key;if(!seen.Add(path)){skipped++;continue;}string address=word?WordAddress(db.Number,m.Item2.Value):Address(db.Number,m.Item2.Value);
     var row=(string[])row0.Clone();row[col("Category")]=r[2]+": Category "+r[2];row[col("Address Type")]=word?"Word":"Bit";row[col("Push Notification")]=push?"True":"False";
     if(word){row[col("Data Format (Read)")]="16-bit Unsigned";row[col("Condition")]="wd: >";}
     foreach(var s in new[]{"Read","Condition"}){row[col("PLC Name ("+s+")")]=plcConnection;row[col("Device Type ("+s+")")]=path;row[col("User-defined Tag ("+s+")")]="True";row[col("Address ("+s+")")]=address;}
     row[col("Content")]=HmiAlarms.Human(b)+(r[1].Length>0?" "+r[1]:"")+".";t.Rows.Add(row);n++;}
    if(n==0&&skipped>0){report.Add(ConvertTags.Csv(db,"SKIP",skipped+" alarms already in the file"));continue;}
    if(n==0)throw new Exception(missing.Count>0?string.Join(" | ",missing):"No known alarm member for this DB type.");
    report.Add(ConvertTags.Csv(db,"ADD",n+" alarms"+(skipped>0?", "+skipped+" already in the file":"")+(missing.Count>0?" / skipped: "+string.Join(" | ",missing):"")));
   }catch(Exception e){report.Add(ConvertTags.Csv(db,"HELD",e.Message));}}
  Xls.Write(output,"Event",new[]{t.Version,t.Headers}.Concat(t.Rows).ToList());report.Add(";;;SUMMARY;"+(t.Rows.Count-before)+" new Weintek alarms");return report;
 }
}
// Yalnizca metin hucreli tek sayfalik BIFF8 .xls yazici (EasyBuilder'in kendi exportuyla ayni format).
public static class Xls {
 static void Rec(BinaryWriter w,int type,byte[] data){w.Write((ushort)type);w.Write((ushort)data.Length);w.Write(data);}
 static byte[] B(Action<BinaryWriter> f){using(var m=new MemoryStream())using(var w=new BinaryWriter(m)){f(w);w.Flush();return m.ToArray();}}
 static byte[] Bof(int dt){return B(w=>{w.Write((ushort)0x0600);w.Write((ushort)dt);w.Write((ushort)0x0DBB);w.Write((ushort)0x07CC);w.Write(0);w.Write(6);});}
 public static void Write(string path,string sheetName,List<string[]> rows){
  var strings=new List<string>();var index=new Dictionary<string,int>();int total=0;
  foreach(var r in rows)foreach(var v in r){if(v==null)continue;total++;if(!index.ContainsKey(v)){index[v]=strings.Count;strings.Add(v);}}
  int cols=rows.Max(r=>r.Length);var wb=new MemoryStream();var w=new BinaryWriter(wb);
  Rec(w,0x0809,Bof(5));Rec(w,0x0042,B(x=>x.Write((ushort)1200)));
  Rec(w,0x003D,B(x=>{x.Write((ushort)0);x.Write((ushort)0);x.Write((ushort)0x4000);x.Write((ushort)0x2000);x.Write((ushort)0x38);x.Write((ushort)0);x.Write((ushort)0);x.Write((ushort)1);x.Write((ushort)0x258);}));
  var font=B(x=>{x.Write((ushort)220);x.Write((ushort)0);x.Write((ushort)0x7FFF);x.Write((ushort)400);x.Write((ushort)0);x.Write((byte)0);x.Write((byte)0);x.Write((byte)0);x.Write((byte)0);x.Write((byte)7);x.Write((byte)0);x.Write(Encoding.ASCII.GetBytes("Calibri"));});
  for(int i=0;i<5;i++)Rec(w,0x0031,font);
  var styleXf=new byte[]{0,0,0,0,0xF5,0xFF,0x20,0,0,0xF4,0,0,0,0,0,0,0,0,0xC0,0x20};var cellXf=new byte[]{0,0,0,0,0x01,0,0x20,0,0,0,0,0,0,0,0,0,0,0,0xC0,0x20};
  for(int i=0;i<15;i++)Rec(w,0x00E0,styleXf);Rec(w,0x00E0,cellXf);Rec(w,0x0293,new byte[]{0,0x80,0,0xFF});
  long sheetPosField=wb.Position+4;var name=Encoding.Unicode.GetBytes(sheetName);Rec(w,0x0085,B(x=>{x.Write(0);x.Write((byte)0);x.Write((byte)0);x.Write((byte)sheetName.Length);x.Write((byte)1);x.Write(name);}));
  WriteSst(w,strings,total);Rec(w,0x000A,new byte[0]);
  long sheetPos=wb.Position;Rec(w,0x0809,Bof(0x10));Rec(w,0x0200,B(x=>{x.Write(0);x.Write(rows.Count);x.Write((ushort)0);x.Write((ushort)cols);x.Write((ushort)0);}));
  for(int r=0;r<rows.Count;r++)for(int c=0;c<rows[r].Length;c++)if(rows[r][c]!=null){int rr=r,cc=c;Rec(w,0x00FD,B(x=>{x.Write((ushort)rr);x.Write((ushort)cc);x.Write((ushort)15);x.Write(index[rows[rr][cc]]);}));}
  Rec(w,0x023E,B(x=>{x.Write((ushort)0x06B6);x.Write((ushort)0);x.Write((ushort)0);x.Write((ushort)0x40);x.Write((ushort)0);x.Write((ushort)0);x.Write((ushort)0);x.Write(0);}));Rec(w,0x000A,new byte[0]);w.Flush();
  var bytes=wb.ToArray();BitConverter.GetBytes((uint)sheetPos).CopyTo(bytes,sheetPosField);
  File.WriteAllBytes(path,Cfb(bytes));
 }
 // SST: 8224 baytlik kayitlara bolunur; bolunen metin CONTINUE'da yeni bayrak bayti (UTF-16) ile surer.
 static void WriteSst(BinaryWriter w,List<string> strings,int total){const int Max=8224;var recs=new List<MemoryStream>();var cur=new MemoryStream();recs.Add(cur);
  Action<byte[]> put=b=>cur.Write(b,0,b.Length);put(BitConverter.GetBytes(total));put(BitConverter.GetBytes(strings.Count));
  foreach(var s in strings){if(Max-cur.Length<5){cur=new MemoryStream();recs.Add(cur);}put(BitConverter.GetBytes((ushort)s.Length));cur.WriteByte(1);int i=0;
   while(i<s.Length){int room=(int)(Max-cur.Length)/2;if(room==0){cur=new MemoryStream();recs.Add(cur);cur.WriteByte(1);continue;}int take=Math.Min(room,s.Length-i);put(Encoding.Unicode.GetBytes(s.Substring(i,take)));i+=take;}}
  for(int i=0;i<recs.Count;i++)Rec(w,i==0?0x00FC:0x003C,recs[i].ToArray());}
 // Tek akisli Compound File (v3, 512 bayt sektor). Akis 4096 bayta tamamlanir ki mini-stream gerekmesin.
 static byte[] Cfb(byte[] stream){const uint End=0xFFFFFFFE,Free=0xFFFFFFFF,FatSec=0xFFFFFFFD;
  int size=Math.Max(stream.Length,4096);int nData=(size+511)/512;int nFat=1;while((nData+nFat+1)>nFat*128)nFat++;if(nFat>109)throw new Exception("Weintek file too large.");
  int dirSec=nData+nFat;var fat=Enumerable.Repeat(Free,nFat*128).ToArray();for(int i=0;i<nData;i++)fat[i]=i==nData-1?End:(uint)(i+1);for(int i=0;i<nFat;i++)fat[nData+i]=FatSec;fat[dirSec]=End;
  var o=new MemoryStream();var w=new BinaryWriter(o);
  w.Write(new byte[]{0xD0,0xCF,0x11,0xE0,0xA1,0xB1,0x1A,0xE1});w.Write(new byte[16]);w.Write((ushort)0x3E);w.Write((ushort)3);w.Write((ushort)0xFFFE);w.Write((ushort)9);w.Write((ushort)6);w.Write(new byte[6]);
  w.Write(0);w.Write(nFat);w.Write(dirSec);w.Write(0);w.Write(4096);w.Write(End);w.Write(0);w.Write(End);w.Write(0);for(int i=0;i<109;i++)w.Write(i<nFat?(uint)(nData+i):Free);
  var data=new byte[nData*512];Array.Copy(stream,data,stream.Length);w.Write(data);foreach(var f in fat)w.Write(f);
  Action<string,byte,uint,uint,uint> entry=(n,type,child,start,len)=>{var nb=new byte[64];if(n!=null)Encoding.Unicode.GetBytes(n).CopyTo(nb,0);w.Write(nb);w.Write((ushort)(n==null?0:(n.Length+1)*2));w.Write(type);w.Write((byte)1);w.Write(Free);w.Write(Free);w.Write(child);w.Write(new byte[16]);w.Write(0);w.Write(0L);w.Write(0L);w.Write(start);w.Write(len);w.Write(0);};
  entry("Root Entry",5,1,End,0);entry("Workbook",2,Free,0,(uint)size);entry(null,0,Free,0,0);entry(null,0,Free,0,0);w.Flush();return o.ToArray();}
}
// EBPro "Data Sampling" (data log) export, one 11-row block per Analog DB, format from the user's weintekAnalog.xlsx.
public static class WeintekDataLog {
 public static List<string> Generate(string output,string plc,List<DbInfo> dbs,string existing){
  var rows=existing!=null?SheetRead.Rows(existing).Select(r=>r.Select(x=>x??"").ToArray()).ToList():new List<string[]>{new[]{"Version: 4"}};
  if(rows.Count==0||rows[0].Length==0||!rows[0][0].StartsWith("Version",StringComparison.OrdinalIgnoreCase))throw new Exception("Existing data log file does not start with 'Version'. Export it again from EBPro.");
  var known=new HashSet<string>(rows.SelectMany(r=>r).Where(v=>v.Contains(".Blocks.")),StringComparer.OrdinalIgnoreCase);
  var names=new HashSet<string>(rows.Where(r=>r.Length>1&&r[0]=="Data Sampling").Select(r=>r[1]),StringComparer.OrdinalIgnoreCase);
  var report=new List<string>{"PLC;DB;Name;Status;Detail"};int added=0;
  foreach(var db in dbs){try{
    if(!string.Equals(db.InstanceOfName,"Analog",StringComparison.OrdinalIgnoreCase))throw new Exception("Data log is made for Analog DBs only.");
    if(db.XmlPath==null)throw new Exception(db.Error??"No DB XML.");
    Tuple<string,int?> m;if(!WeintekAlarms.Members(db.XmlPath).TryGetValue("value",out m))throw new Exception("DB has no 'value' member.");
    if(m.Item1!="real")throw new Exception("value is not Real ("+m.Item1+").");if(m.Item2==null)throw new Exception("value has no absolute address (optimized DB?)");
    string path=(db.PlcName??"PLC_1")+".Blocks."+(string.IsNullOrEmpty(db.Folder)?"":db.Folder+".")+db.Name+".value";
    if(known.Contains(path)){report.Add(ConvertTags.Csv(db,"SKIP","already in the file"));continue;}
    string name=HmiAlarms.Base(db.Name),unique=name;int k=1;while(names.Contains(unique))unique=name+"_"+k++;names.Add(unique);known.Add(path);
    if(m.Item2.Value/8>9999)throw new Exception("Byte offset above 9999; no Weintek address.");string addr=db.Number+(m.Item2.Value/8).ToString("D4");
    var read=new[]{plc,path,"System Tag: Off","User-defined Tag: On",addr,"IDX: null"};
    rows.Add(new[]{"Data Sampling",unique});rows.Add(new[]{"","Sample Mode","Time-based","600000 ms"});rows.Add(new[]{"","","High Priority: Off"});
    rows.Add(new[]{"","Read Address"}.Concat(read).ToArray());rows.Add(new[]{"","Data Record"});
    rows.Add(new[]{"","",HmiAlarms.Human(name),"32-bit Float","Left of decimal Pt. 11","Right of decimal Pt. 0","Leading zero Off"}.Concat(read).ToArray());
    rows.Add(new[]{"","History File","USB Disk"});rows.Add(new[]{"","","Preservation Limit","65535 day(s)/file(s)"});rows.Add(new[]{"","","Sync Status Address: Off"});
    rows.Add(new[]{"","","File Name",unique});rows.Add(new[]{"","","Auto Sync Periodically","30 min(s)"});
    added++;report.Add(ConvertTags.Csv(db,"ADD",unique+" / "+addr));
   }catch(Exception e){report.Add(ConvertTags.Csv(db,"HELD",e.Message));}}
  SheetWrite.Xlsx(output,"sheet1",rows);report.Add(";;;SUMMARY;"+added+" new Weintek data logs");return report;}
}
// Shared-string .xlsx writer in the same shape as EBPro's own export (every cell a string, empty ones included).
public static class SheetWrite {
 static string Col(int c){string s="";for(c++;c>0;c=(c-1)/26)s=(char)('A'+(c-1)%26)+s;return s;}
 public static void Xlsx(string path,string sheet,List<string[]> rows){
  const string ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main",rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships",ct="application/vnd.openxmlformats-officedocument.spreadsheetml.";
  var sst=new List<string>();var index=new Dictionary<string,int>();var data=new StringBuilder();int total=0;
  for(int r=0;r<rows.Count;r++){data.Append("<row r=\""+(r+1)+"\">");for(int c=0;c<rows[r].Length;c++){string v=rows[r][c]??"";int i;if(!index.TryGetValue(v,out i)){i=sst.Count;index[v]=i;sst.Add(v);}total++;data.Append("<c r=\""+Col(c)+(r+1)+"\" t=\"s\"><v>"+i+"</v></c>");}data.Append("</row>");}
  var parts=new Dictionary<string,string>{
   {"[Content_Types].xml","<?xml version=\"1.0\" encoding=\"UTF-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override ContentType=\""+ct+"sheet.main+xml\" PartName=\"/xl/workbook.xml\"/><Override ContentType=\""+ct+"styles+xml\" PartName=\"/xl/styles.xml\"/><Override ContentType=\""+ct+"worksheet+xml\" PartName=\"/xl/worksheets/sheet1.xml\"/><Override ContentType=\""+ct+"sharedStrings+xml\" PartName=\"/xl/sharedStrings.xml\"/></Types>"},
   {"_rels/.rels","<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Target=\"xl/workbook.xml\" Type=\""+rel+"/officeDocument\" Id=\"rId1\"/></Relationships>"},
   {"xl/workbook.xml","<?xml version=\"1.0\" encoding=\"UTF-8\"?><workbook xmlns:r=\""+rel+"\" xmlns=\""+ns+"\"><workbookPr/><bookViews><workbookView activeTab=\"0\"/></bookViews><sheets><sheet name=\""+System.Security.SecurityElement.Escape(sheet)+"\" sheetId=\"1\" r:id=\"rId2\"/></sheets><calcPr fullCalcOnLoad=\"true\"/></workbook>"},
   {"xl/_rels/workbook.xml.rels","<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Target=\"styles.xml\" Type=\""+rel+"/styles\" Id=\"rId1\"/><Relationship Target=\"worksheets/sheet1.xml\" Type=\""+rel+"/worksheet\" Id=\"rId2\"/><Relationship Target=\"sharedStrings.xml\" Type=\""+rel+"/sharedStrings\" Id=\"rId3\"/></Relationships>"},
   {"xl/styles.xml","<?xml version=\"1.0\" encoding=\"UTF-8\"?><styleSheet xmlns=\""+ns+"\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"},
   {"xl/worksheets/sheet1.xml","<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\""+ns+"\" xmlns:r=\""+rel+"\"><sheetFormatPr defaultRowHeight=\"15\"/><sheetData>"+data+"</sheetData></worksheet>"},
   {"xl/sharedStrings.xml","<?xml version=\"1.0\" encoding=\"UTF-8\"?><sst xmlns=\""+ns+"\" count=\""+total+"\" uniqueCount=\""+sst.Count+"\">"+string.Concat(sst.Select(v=>v.Length==0?"<si><t/></si>":"<si><t>"+System.Security.SecurityElement.Escape(v)+"</t></si>"))+"</sst>"}};
  if(File.Exists(path))File.Delete(path);
  using(var z=ZipFile.Open(path,ZipArchiveMode.Create))foreach(var p in parts)using(var w=new StreamWriter(z.CreateEntry(p.Key).Open(),new UTF8Encoding(false)))w.Write(p.Value);
 }
}
// Reads the first sheet of an .xls (BIFF8) or .xlsx file as text rows (null = empty cell).
public static class SheetRead {
 public static List<string[]> Rows(string path){var cells=new Dictionary<long,string>();
  if(path.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase))Xlsx(path,cells);else Xls(File.ReadAllBytes(path),cells);
  var list=new List<string[]>();foreach(var g in cells.GroupBy(c=>c.Key>>16).OrderBy(g=>g.Key)){while(list.Count<g.Key)list.Add(new string[0]);var row=new string[g.Max(c=>(int)(c.Key&0xFFFF))+1];foreach(var c in g)row[(int)(c.Key&0xFFFF)]=c.Value;list.Add(row);}return list;}
 static void Put(Dictionary<long,string> cells,byte[] b,string v){cells[((long)BitConverter.ToUInt16(b,0)<<16)|BitConverter.ToUInt16(b,2)]=v;}
 static void Xlsx(string path,Dictionary<long,string> cells){XNamespace m="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  using(var z=ZipFile.OpenRead(path)){var sst=new List<string>();var se=z.GetEntry("xl/sharedStrings.xml");if(se!=null)using(var s=se.Open())sst=XDocument.Load(s).Root.Elements(m+"si").Select(si=>string.Concat(si.Descendants(m+"t").Select(x=>x.Value))).ToList();
   var sheet=z.Entries.Where(e=>e.FullName.StartsWith("xl/worksheets/",StringComparison.Ordinal)&&e.FullName.EndsWith(".xml",StringComparison.Ordinal)).OrderBy(e=>e.FullName.Length).ThenBy(e=>e.FullName).FirstOrDefault();if(sheet==null)throw new Exception("No worksheet in "+Path.GetFileName(path));
   using(var s=sheet.Open())foreach(var c in XDocument.Load(s).Descendants(m+"c")){string rf=(string)c.Attribute("r");if(rf==null)continue;int col=0,i=0;while(i<rf.Length&&char.IsLetter(rf[i]))col=col*26+rf[i++]-'A'+1;long row=long.Parse(rf.Substring(i))-1;
    string t=(string)c.Attribute("t"),v=(string)c.Element(m+"v");string val=t=="s"&&v!=null?sst[int.Parse(v)]:t=="inlineStr"?string.Concat(c.Descendants(m+"t").Select(x=>x.Value)):v;if(val!=null)cells[(row<<16)|(uint)(col-1)]=val;}}}
 class Chunks {readonly List<byte[]> c;int i,p;public Chunks(List<byte[]> c){this.c=c;}
  byte[] Raw(int n){var o=new byte[n];int w=0;while(n>0){if(p>=c[i].Length){i++;p=0;}int take=Math.Min(n,c[i].Length-p);Array.Copy(c[i],p,o,w,take);p+=take;w+=take;n-=take;}return o;}
  public string Str(){int cch=BitConverter.ToUInt16(Raw(2),0),f=Raw(1)[0];bool hi=(f&1)!=0;int runs=(f&8)!=0?BitConverter.ToUInt16(Raw(2),0):0,ext=(f&4)!=0?BitConverter.ToInt32(Raw(4),0):0;var sb=new StringBuilder();int got=0;
   // a string split by CONTINUE restarts with a new flag byte
   while(got<cch){if(p>=c[i].Length){i++;p=0;hi=(Raw(1)[0]&1)!=0;}int take=Math.Min(cch-got,(c[i].Length-p)/(hi?2:1));if(take==0)throw new Exception("Broken .xls string table.");var b=Raw(take*(hi?2:1));sb.Append(hi?Encoding.Unicode.GetString(b):Encoding.GetEncoding(28591).GetString(b));got+=take;}
   Raw(4*runs+ext);return sb.ToString();}}
 static double Rk(uint v){double x=(v&2)!=0?(double)((int)v>>2):BitConverter.Int64BitsToDouble((long)(v&0xFFFFFFFC)<<32);return (v&1)!=0?x/100:x;}
 static void Xls(byte[] d,Dictionary<long,string> cells){var wb=Workbook(d);var sst=new List<string>();var recs=new List<KeyValuePair<int,byte[]>>();
  for(int pos=0;pos+4<=wb.Length;){int t=BitConverter.ToUInt16(wb,pos),l=Math.Min(BitConverter.ToUInt16(wb,pos+2),wb.Length-pos-4);var b=new byte[l];Array.Copy(wb,pos+4,b,0,l);recs.Add(new KeyValuePair<int,byte[]>(t,b));pos+=4+l;}
  for(int k=0;k<recs.Count;k++){int t=recs[k].Key;var b=recs[k].Value;
   if(t==0xFC){var parts=new List<byte[]>{b.Skip(8).ToArray()};for(int j=k+1;j<recs.Count&&recs[j].Key==0x3C;j++)parts.Add(recs[j].Value);var r=new Chunks(parts);int n=BitConverter.ToInt32(b,4);for(int q=0;q<n;q++)sst.Add(r.Str());}
   else if(t==0xFD)Put(cells,b,sst[BitConverter.ToInt32(b,6)]);
   else if(t==0x204)Put(cells,b,new Chunks(new List<byte[]>{b.Skip(6).ToArray()}).Str());
   else if(t==0x203)Put(cells,b,BitConverter.ToDouble(b,6).ToString(CultureInfo.InvariantCulture));
   else if(t==0x27E)Put(cells,b,Rk(BitConverter.ToUInt32(b,6)).ToString(CultureInfo.InvariantCulture));
   else if(t==0x205&&b[7]==0)Put(cells,b,b[6]!=0?"TRUE":"FALSE");}}
 // Compound File: follow the FAT chain of the "Workbook" stream.
 static byte[] Workbook(byte[] d){if(d.Length<512||BitConverter.ToUInt32(d,0)!=0xE011CFD0)throw new Exception("Not an Excel .xls file.");int ss=1<<BitConverter.ToUInt16(d,0x1E);
  var difat=new List<int>();for(int q=0;q<109;q++)difat.Add(BitConverter.ToInt32(d,0x4C+q*4));int dd=BitConverter.ToInt32(d,0x44),nd=BitConverter.ToInt32(d,0x48);
  for(int q=0;q<nd;q++){int o=(dd+1)*ss;for(int w=0;w<ss/4-1;w++)difat.Add(BitConverter.ToInt32(d,o+w*4));dd=BitConverter.ToInt32(d,o+ss-4);}
  var fat=new List<uint>();foreach(var n in difat.Take(BitConverter.ToInt32(d,0x2C))){int o=(n+1)*ss;for(int w=0;w<ss/4;w++)fat.Add(BitConverter.ToUInt32(d,o+w*4));}
  Func<int,byte[]> chain=start=>{var ms=new MemoryStream();int guard=0;for(uint n=(uint)start;n<0xFFFFFFFA&&guard++<fat.Count;n=fat[(int)n])ms.Write(d,(int)(n+1)*ss,Math.Min(ss,d.Length-(int)(n+1)*ss));return ms.ToArray();};
  var dir=chain(BitConverter.ToInt32(d,0x30));
  for(int e=0;e+128<=dir.Length;e+=128){int nl=BitConverter.ToUInt16(dir,e+0x40);string name=nl>=2?Encoding.Unicode.GetString(dir,e,nl-2):"";if(name!="Workbook"&&name!="Book")continue;
   int size=BitConverter.ToInt32(dir,e+0x78);if(size<4096)throw new Exception("Small .xls files (mini stream) are not supported. Save it as .xlsx.");var all=chain(BitConverter.ToInt32(dir,e+0x74));var r=new byte[Math.Min(size,all.Length)];Array.Copy(all,r,r.Length);return r;}
  throw new Exception("No Workbook stream in the .xls file.");}
}
}
