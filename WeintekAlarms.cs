using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Xml.Linq;

namespace TiaWincc {
// Weintek EasyBuilder Pro "Event (Alarm) Log" .xls exportu: her alarm bir Bool uye, kullanici tanimli (TIA) tag + mutlak DBnBit adresi.
public static class WeintekAlarms {
 // member path, text suffix, category (0 = error, 1 = warning), FB type ("" = any), kind. Bit = Bool member; Word = alarm while the word is > 0.
 static readonly string[][] Rules={
  new[]{"atRed","","0"},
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
 public static List<string> Generate(string output,string plcConnection,List<DbInfo> dbs){
  var t=Template();var row0=t.Rows[0];t.Rows.Clear();Func<string,int> col=h=>{int i=Array.IndexOf(t.Headers,h);if(i<0)throw new Exception("Weintek template is missing column: "+h);return i;};
  var report=new List<string>{"PLC;DB;Name;Status;Detail"};var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
  foreach(var db in dbs){try{
    if(db.XmlPath==null)throw new Exception(db.Error??"DB XML yok.");var members=Members(db.XmlPath);int n=0;var missing=new List<string>();
    string folder=string.IsNullOrEmpty(db.Folder)?"":db.Folder+".",b=HmiAlarms.Base(db.Name);
    foreach(var r in Rules){if(r.Length>3&&!string.Equals(r[3],db.InstanceOfName,StringComparison.OrdinalIgnoreCase))continue;bool word=r.Length>4&&r[4]=="word";
     Tuple<string,int?> m;string key=members.Keys.FirstOrDefault(k=>string.Equals(k,r[0],StringComparison.OrdinalIgnoreCase));if(key==null||!members.TryGetValue(key,out m))continue;
     if(word?m.Item1!="word"&&m.Item1!="uint"&&m.Item1!="int":m.Item1!="bool"){missing.Add(key+" is not "+(word?"16-bit":"Bool"));continue;}if(m.Item2==null){missing.Add(key+" has no absolute address (optimized DB?)");continue;}
     string path=(db.PlcName??"PLC_1")+".Blocks."+folder+db.Name+"."+key;if(!seen.Add(path))continue;string address=word?WordAddress(db.Number,m.Item2.Value):Address(db.Number,m.Item2.Value);
     var row=(string[])row0.Clone();row[col("Category")]=r[2]+": Category "+r[2];row[col("Address Type")]=word?"Word":"Bit";
     if(word){row[col("Data Format (Read)")]="16-bit Unsigned";row[col("Condition")]="wd: >";}
     foreach(var s in new[]{"Read","Condition"}){row[col("PLC Name ("+s+")")]=plcConnection;row[col("Device Type ("+s+")")]=path;row[col("User-defined Tag ("+s+")")]="True";row[col("Address ("+s+")")]=address;}
     row[col("Content")]=HmiAlarms.Human(b)+(r[1].Length>0?" "+r[1]:"")+".";t.Rows.Add(row);n++;}
    if(n==0)throw new Exception(missing.Count>0?string.Join(" | ",missing):"No known alarm member for this DB type.");
    report.Add(ConvertTags.Csv(db,"ADD",n+" alarms"+(missing.Count>0?" / skipped: "+string.Join(" | ",missing):"")));
   }catch(Exception e){report.Add(ConvertTags.Csv(db,"HELD",e.Message));}}
  Xls.Write(output,"Event",new[]{t.Version,t.Headers}.Concat(t.Rows).ToList());report.Add(";;;SUMMARY;"+t.Rows.Count+" Weintek alarms");return report;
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
}
