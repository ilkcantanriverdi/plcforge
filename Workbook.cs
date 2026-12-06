using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using System.Security.Cryptography;

namespace TiaWincc {
public class Book {
 public static readonly XNamespace N="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
 public Dictionary<string,byte[]> Parts=new Dictionary<string,byte[]>();
 Dictionary<string,string> sheets=new Dictionary<string,string>();
 List<string> strings; XDocument shared; readonly int headerRow;
 public HashSet<string> Numeric=new HashSet<string>(new[]{"Length","Linear scaling","Substitute value at low limit","Substitute value at high limit","Substitute value as start value","Substitute value on connection errors","Computer-local","Synchronization","Runtime persistence","OPC write protection","OPC read protection","Good Manufacturing Practices","WinCC Cloud","Read authorization","Write authorization"});
 // WinCC Configuration Studio basliklari 3. satirda, TIA HMI exportlari 1. satirda.
 public Book(string file,int headerRow=3) {this.headerRow=headerRow;
  using(var z=ZipFile.OpenRead(file)) foreach(var e in z.Entries) using(var s=e.Open()) using(var m=new MemoryStream()){s.CopyTo(m);Parts[e.FullName]=m.ToArray();}
  if(!Parts.ContainsKey("xl/sharedStrings.xml"))throw new Exception("sharedStrings.xml missing. Export the template from WinCC Configuration Studio as XLSX.");
  shared=Doc("xl/sharedStrings.xml");strings=shared.Root.Elements(N+"si").Select(x=>string.Concat(x.Descendants(N+"t").Select(t=>t.Value))).ToList();
  var rels=Doc("xl/_rels/workbook.xml.rels").Root.Elements().ToDictionary(x=>(string)x.Attribute("Id"),x=>(string)x.Attribute("Target"));
  XNamespace r="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  foreach(var s in Doc("xl/workbook.xml").Descendants(N+"sheet")){string t=rels[(string)s.Attribute(r+"id")];sheets[(string)s.Attribute("name")]=t.StartsWith("/")?t.TrimStart('/') : "xl/"+t;}
 }
 XDocument Doc(string p){using(var s=new MemoryStream(Parts[p]))return XDocument.Load(s,LoadOptions.PreserveWhitespace);}
 public static int Col(string s){int n=0;foreach(char c in Regex.Match(s,"^[A-Z]+").Value)n=n*26+c-64;return n-1;}
 static string ColName(int n){string s="";while(n>0){int a=(n-1)%26;s=(char)(65+a)+s;n=(n-1)/26;}return s;}
 public List<string> Headers(string name){return Values(Doc(sheets[name]).Root.Element(N+"sheetData").Elements(N+"row").First(x=>(int)x.Attribute("r")==headerRow));}
 List<string> Values(XElement r){var a=new List<string>();foreach(var c in r.Elements(N+"c")){int i=Col((string)c.Attribute("r"));while(a.Count<=i)a.Add(null);string type=(string)c.Attribute("t"),v=(string)c.Element(N+"v");a[i]=type=="s"?strings[int.Parse(v)]:type=="inlineStr"?string.Concat(c.Descendants(N+"t").Select(t=>t.Value)):v;}return a;}
 public List<Dictionary<string,string>> Rows(string name){if(!sheets.ContainsKey(name))throw new Exception("Template is missing sheet: "+name);var h=Headers(name);return Doc(sheets[name]).Root.Element(N+"sheetData").Elements(N+"row").Where(r=>(int)r.Attribute("r")>headerRow).Select(r=>Values(r)).Where(v=>v.Count>0&&!string.IsNullOrEmpty(v[0])).Select(v=>h.Select((x,i)=>new {Key=x,Value=i<v.Count?v[i]:null}).Where(x=>x.Key!=null).ToDictionary(x=>x.Key,x=>x.Value)).ToList();}
 public void Append(string sheet,List<Dictionary<string,string>> rows){if(rows.Count==0)return;var d=Doc(sheets[sheet]);var sd=d.Root.Element(N+"sheetData");var h=Headers(sheet);int n=sd.Elements(N+"row").Max(x=>(int)x.Attribute("r"));var index=new Dictionary<string,int>();for(int i=0;i<strings.Count;i++)if(!index.ContainsKey(strings[i]))index[strings[i]]=i;
  foreach(var record in rows){var r=new XElement(N+"row",new XAttribute("r",++n));for(int i=0;i<h.Count;i++){string v;if(h[i]==null||!record.TryGetValue(h[i],out v)||v==null)continue;var c=new XElement(N+"c",new XAttribute("r",ColName(i+1)+n));double val;if(Numeric.Contains(h[i])&&double.TryParse(v,NumberStyles.Float,CultureInfo.InvariantCulture,out val)){c.Add(new XElement(N+"v",v));}else{int si;if(!index.TryGetValue(v,out si)){si=strings.Count;strings.Add(v);index[v]=si;shared.Root.Add(new XElement(N+"si",new XElement(N+"t",new XAttribute(XNamespace.Xml+"space","preserve"),v)));}c.SetAttributeValue("t","s");c.Add(new XElement(N+"v",si));}r.Add(c);}sd.Add(r);}
  var dim=d.Root.Element(N+"dimension");if(dim!=null)dim.SetAttributeValue("ref","A1:"+ColName(h.Count)+n);Parts[sheets[sheet]]=XmlBytes(d);
 }
 static byte[] XmlBytes(XDocument d){using(var m=new MemoryStream()){d.Save(m,SaveOptions.DisableFormatting);return m.ToArray();}}
 public void Save(string path){shared.Root.SetAttributeValue("uniqueCount",strings.Count);shared.Root.SetAttributeValue("count",sheets.Values.Sum(p=>Regex.Matches(Encoding.UTF8.GetString(Parts[p]),"\\bt=\"s\"").Count));Parts["xl/sharedStrings.xml"]=XmlBytes(shared);using(var z=ZipFile.Open(path,ZipArchiveMode.Create))foreach(var p in Parts){var e=z.CreateEntry(p.Key,CompressionLevel.Optimal);using(var s=e.Open())s.Write(p.Value,0,p.Value.Length);}}
 public static string Get(Dictionary<string,string> r,string k){string v;return r.TryGetValue(k,out v)?v:null;}
}
public class Field {public string Name,Type;public int Bit;}
public class DbInfo {public string Plc,Name,Layout,XmlPath,Error,InstanceOfName,PlcName,Folder;public int Number;public List<Field> Fields=new List<Field>();public override string ToString(){return Plc+" · DB"+Number+" · "+Name+" · "+Layout;}}
public static class ConvertTags {
 public static string Canon(string t){t=(t??"").Trim().Trim('"').ToLowerInvariant();switch(t){case "binary tag":return "bool";case "unsigned 8-bit value":return "byte";case "signed 8-bit value":return "sint";case "unsigned 16-bit value":return "word";case "signed 16-bit value":return "int";case "unsigned 32-bit value":return "dword";case "signed 32-bit value":return "dint";case "floating-point number 32-bit ieee 754":return "real";case "floating-point number 64-bit ieee 754":return "lreal";}return t;}
 static int Size(string t){switch(t){case "bool":return 1;case "byte":case "char":case "sint":case "usint":return 8;case "word":case "int":case "uint":case "date":case "s5time":return 16;case "real":case "dword":case "dint":case "udint":case "time":case "tod":case "time_of_day":return 32;case "lreal":case "lword":case "lint":case "ulint":case "ltime":case "dt":case "date_and_time":return 64;}
  var m=Regex.Match(t,@"^string\s*\[\s*(\d+)\s*\]$");if(m.Success)return (int.Parse(m.Groups[1].Value)+2)*8;
  if(t=="string")return 256*8;throw new Exception("Unsupported/unresolved member type: "+t+". Address not guessed.");
 }
 public static DbInfo Parse(string path,string plc){var d=XDocument.Load(path);var block=d.Descendants().FirstOrDefault(x=>x.Name.LocalName=="SW.Blocks.GlobalDB"||x.Name.LocalName=="SW.Blocks.InstanceDB"||x.Name.LocalName=="SW.Blocks.ArrayDB");if(block==null)throw new Exception("DB XML not found");var at=block.Elements().First(x=>x.Name.LocalName=="AttributeList");Func<string,string> get=k=>at.Elements().Where(x=>x.Name.LocalName==k).Select(x=>x.Value).FirstOrDefault();var db=new DbInfo{Plc=plc,Name=get("Name"),Number=int.Parse(get("Number")),Layout=get("MemoryLayout"),InstanceOfName=get("InstanceOfName"),XmlPath=path};
  if(db.Layout!="Standard"){db.Error="Optimized DB: no absolute addresses without symbolic access.";return db;}
  try{
   var direct=at.Descendants().Where(x=>x.Name.LocalName=="Sections"&&x.Parent.Name.LocalName=="Interface").SelectMany(x=>x.Elements()).Where(x=>x.Name.LocalName=="Section"&&(string)x.Attribute("Name")!="Temp"&&(string)x.Attribute("Name")!="Constant").SelectMany(x=>x.Elements().Where(m=>m.Name.LocalName=="Member")).ToList();
   // WithReadOnly exports supply authoritative absolute bit offsets, including FB section packing.
   if(direct.Count>0&&direct.All(m=>Offset(m)!=null)){
    foreach(var m in direct){int offset;if(!int.TryParse(Offset(m),out offset)||offset<0)throw new Exception("Invalid TIA offset: "+(string)m.Attribute("Name"));db.Fields.Add(new Field{Name=(string)m.Attribute("Name"),Type=Canon((string)m.Attribute("Datatype")),Bit=offset});}
    return db;
   }
   if(direct.Any(m=>Offset(m)!=null))throw new Exception("TIA offsets partly missing; addresses not calculated.");
   int bit=0;var sections=at.Descendants().Where(x=>x.Name.LocalName=="Sections"&&x.Parent.Name.LocalName=="Interface").FirstOrDefault();if(sections==null)throw new Exception("DB interface not found.");
   foreach(var section in sections.Elements().Where(x=>x.Name.LocalName=="Section")){string sn=(string)section.Attribute("Name");if(sn=="Temp"||sn=="Constant")continue;if(sn=="InOut"&&section.Elements().Any(x=>x.Name.LocalName=="Member"))throw new Exception("InOut pointer member present; standard layout addressing cannot be verified.");bit=((bit+15)/16)*16;foreach(var m in section.Elements().Where(x=>x.Name.LocalName=="Member"))Place(m,"",ref bit,db.Fields);}
  }catch(Exception e){db.Fields.Clear();db.Error=e.Message;}return db;
 }
 static string Offset(XElement m){var a=m.Elements().FirstOrDefault(x=>x.Name.LocalName=="AttributeList");return a==null?null:a.Elements().Where(x=>x.Name.LocalName=="IntegerAttribute"&&(string)x.Attribute("Name")=="Offset").Select(x=>x.Value).FirstOrDefault();}
 static Field Resolve(DbInfo db,string name){var f=db.Fields.FirstOrDefault(x=>string.Equals(x.Name,name,StringComparison.OrdinalIgnoreCase));if(f!=null)return f;string alias=null;
  if(string.Equals(db.InstanceOfName,"Analog",StringComparison.OrdinalIgnoreCase)&&name=="alarmDelaySet")alias="alarmDelay";
  if((db.InstanceOfName??"").StartsWith("ControlFlex",StringComparison.OrdinalIgnoreCase)&&name=="hand")alias="manual";
  if(string.Equals(db.InstanceOfName,"Maintanence",StringComparison.OrdinalIgnoreCase)&&name=="setDelay")alias="setDay";
  return alias==null?null:db.Fields.FirstOrDefault(x=>string.Equals(x.Name,alias,StringComparison.OrdinalIgnoreCase));
 }
 static bool Compatible(string a,string b){a=Canon(a);b=Canon(b);if(a==b)return true;
  // Preserve the WinCC template's signedness. These PLC integer types have the same raw storage.
  var word=new[]{"word","int","uint"};var dword=new[]{"dword","dint","udint"};var bytes=new[]{"byte","sint","usint"};
  return word.Contains(a)&&word.Contains(b)||dword.Contains(a)&&dword.Contains(b)||bytes.Contains(a)&&bytes.Contains(b);
 }
 static string Mismatch(DbInfo db,List<Dictionary<string,string>> elements){string type=Preferred(db);var definitions=elements.Where(e=>Book.Get(e,"Structure type")==type).ToList();if(definitions.Count==0)return "No WinCC structure matched. FB: "+db.InstanceOfName;
  var errors=new List<string>();foreach(var e in definitions){var f=Resolve(db,Book.Get(e,"Name"));int b,bit;if(f==null){errors.Add(Book.Get(e,"Name")+": no PLC member");continue;}if(!Compatible(Book.Get(e,"Data type"),f.Type))errors.Add(Book.Get(e,"Name")+": type mismatch ("+f.Type+")");if(int.TryParse(Book.Get(e,"AS offset"),out b)&&int.TryParse(Book.Get(e,"AS offset bit"),out bit)&&f.Bit!=b*8+bit)errors.Add(Book.Get(e,"Name")+": WinCC "+b+"."+bit+", TIA "+(f.Bit/8)+"."+(f.Bit%8));}return type+" did not match: "+string.Join(" | ",errors);
 }
 static string Preferred(DbInfo db){switch((db.InstanceOfName??"").ToLowerInvariant()){case "analog":return "analog";case "digitalstatus":return "digital";case "controlflex":return "controlFlex";case "controlflexvfd":return "controlFlexVfd";case "maintanence":return "maintanence";}return null;}
 static void Place(XElement m,string prefix,ref int bit,List<Field> fields){string name=prefix+(string)m.Attribute("Name"),type=Canon((string)m.Attribute("Datatype"));var nested=m.Elements().Where(x=>x.Name.LocalName=="Member").ToList();if(nested.Count==0){var sections=m.Elements().FirstOrDefault(x=>x.Name.LocalName=="Sections");if(sections!=null)nested=sections.Elements().SelectMany(s=>s.Elements().Where(x=>x.Name.LocalName=="Member")).ToList();}
  if(nested.Count>0){if(type!="struct")throw new Exception("Exact layout of nested UDT/array not verified: "+name);bit=((bit+15)/16)*16;foreach(var n in nested)Place(n,name+".",ref bit,fields);bit=((bit+15)/16)*16;return;}
  int size=Size(type);if(type!="bool"){bit=((bit+7)/8)*8;if(size>=16)bit=((bit+15)/16)*16;}fields.Add(new Field{Name=name,Type=type,Bit=bit});bit+=size;
 }
 public static string TagName(string dbName,string prefix){prefix=prefix??"";string name=(dbName??"").Trim();if(prefix.Length>0&&name.StartsWith(prefix,StringComparison.OrdinalIgnoreCase))name=name.Substring(prefix.Length);
  if(name.EndsWith("DB",StringComparison.OrdinalIgnoreCase))name=name.Substring(0,name.Length-2).TrimEnd('_').TrimEnd();
  if(name.Length==0)throw new Exception("Tag name is empty after removing the DB suffix.");
  return prefix+char.ToUpperInvariant(name[0])+name.Substring(1);
 }
 public static List<string> Generate(string template,string output,string connection,string prefix,List<DbInfo> dbs){var w=new Book(template);var structures=w.Rows("Structure tags");var tags=w.Rows("Tags");var elements=w.Rows("Structure type elements");if(!w.Rows("Connections").Any(r=>Book.Get(r,"Name")==connection))throw new Exception("Template has no connection: "+connection);
  var newStructures=new List<Dictionary<string,string>>();var newTags=new List<Dictionary<string,string>>();var names=new HashSet<string>(structures.Select(s=>Book.Get(s,"Name")).Concat(tags.Select(s=>Book.Get(s,"Name"))),StringComparer.OrdinalIgnoreCase);var report=new List<string>{"PLC;DB;Name;Status;Detail"};
  foreach(var db in dbs){try{if(db.Error!=null)throw new Exception(db.Error);if(db.Layout!="Standard")throw new Exception("Not a Standard DB");string name=TagName(db.Name,prefix);

   var matches=new List<string>();foreach(var group in elements.GroupBy(r=>Book.Get(r,"Structure type"))){bool ok=true;foreach(var e in group){var f=Resolve(db,Book.Get(e,"Name"));int byteOffset,bitOffset;if(f==null||!Compatible(Book.Get(e,"Data type"),f.Type)||!int.TryParse(Book.Get(e,"AS offset"),out byteOffset)||!int.TryParse(Book.Get(e,"AS offset bit"),out bitOffset)||f.Bit!=byteOffset*8+bitOffset){ok=false;break;}}if(ok&&group.Any())matches.Add(group.Key);}
   string preferred=Preferred(db);if(preferred!=null&&matches.Contains(preferred))matches=new List<string>{preferred};
   if(matches.Count!=1)throw new Exception(matches.Count==0?Mismatch(db,elements):"Several structures matched; FB type cannot decide: "+string.Join(",",matches));
   string type=matches[0];
   var sameAddress=structures.Concat(newStructures).FirstOrDefault(r=>string.Equals(Book.Get(r,"Connection"),connection,StringComparison.OrdinalIgnoreCase)&&AddressKey(Book.Get(r,"Address"))==AddressKey("DB"+db.Number+",DBB0"));
   if(sameAddress!=null){if(!string.Equals(Book.Get(sameAddress,"Data type"),type,StringComparison.OrdinalIgnoreCase))throw new Exception("A different structure exists at the same connection/DB address: "+Book.Get(sameAddress,"Name"));report.Add(Csv(db,"SKIP","Same connection, DB address and structure already exist: "+Book.Get(sameAddress,"Name")));continue;}
   if(names.Contains(name))throw new Exception("Tag name exists with a different connection/address: "+name);
   var exemplar=structures.FirstOrDefault(s=>Book.Get(s,"Data type")==type&&Regex.IsMatch(Book.Get(s,"Address")??"",@"^DB\d+,DBB0$"));if(exemplar==null)throw new Exception("No example structure tag rooted at DBB0: "+type);
   string original=Book.Get(exemplar,"Name");var memberRows=tags.Where(t=>(Book.Get(t,"Name")??"").StartsWith(original+".",StringComparison.Ordinal)).ToList();if(memberRows.Count==0)throw new Exception("Example structure has no member tags: "+original);
   var expected=elements.Where(e=>Book.Get(e,"Structure type")==type).ToList();memberRows=memberRows.Where(t=>expected.Any(e=>Book.Get(t,"Name")==original+"."+Book.Get(e,"Name"))).ToList();if(expected.Any(e=>!memberRows.Any(t=>Book.Get(t,"Name")==original+"."+Book.Get(e,"Name"))))throw new Exception("Template structure member tags are incomplete.");
   if(memberRows.Any(m=>names.Contains(name+Book.Get(m,"Name").Substring(original.Length))))throw new Exception("New member name collides with an existing tag.");
   var root=new Dictionary<string,string>(exemplar);root["Name"]=name;root["Connection"]=connection;root["Group"]=null;root["Address"]="DB"+db.Number+",DBB0";root["AS tag name"]=null;root["Name space"]=null;root["Comment"]="TIA V21 / "+db.Plc+" / DB"+db.Number+" / "+db.Name;
   var prepared=new List<Dictionary<string,string>>();foreach(var m in memberRows){string address=Book.Get(m,"Address")??"";var am=Regex.Match(address,@"^DB\d+,[A-Z]+(\d+)(?:\.(\d+))?$");if(!am.Success)throw new Exception("Example member has no recognised absolute DB address.");string memberName=Book.Get(m,"Name").Substring(original.Length+1);var definition=expected.Single(e=>Book.Get(e,"Name")==memberName);int byteAt=int.Parse(am.Groups[1].Value),bitAt=am.Groups[2].Success?int.Parse(am.Groups[2].Value):0;if(byteAt!=int.Parse(Book.Get(definition,"AS offset"))||bitAt!=int.Parse(Book.Get(definition,"AS offset bit")))throw new Exception("Template member address does not match the structure offset: "+memberName);var nr=new Dictionary<string,string>(m);nr["Name"]=name+Book.Get(m,"Name").Substring(original.Length);nr["Connection"]=connection;nr["Group"]=null;nr["Address"]=Regex.Replace(address,@"^DB\d+,","DB"+db.Number+",");nr["AS tag name"]=null;nr["Name space"]=null;prepared.Add(nr);}
   newStructures.Add(root);newTags.AddRange(prepared);names.Add(name);foreach(var m in prepared)names.Add(m["Name"]);report.Add(Csv(db,"ADD",name+" / "+type+" / "+prepared.Count+" members / FB: "+db.InstanceOfName+" / TIA offsets verified"));
  }catch(Exception e){report.Add(Csv(db,"HELD",e.Message));}}
  w.Append("Structure tags",newStructures);w.Append("Tags",newTags);w.Save(output);var check=new Book(output);if(check.Rows("Structure tags").Count!=structures.Count+newStructures.Count||check.Rows("Tags").Count!=tags.Count+newTags.Count)throw new Exception("Output row check failed.");report.Add(";;;SUMMARY;"+newStructures.Count+" new structures / "+newTags.Count+" new members");return report;
 }
 static string AddressKey(string s){return Regex.Replace(s??"",@"\s+","").ToUpperInvariant();}
 static byte[] Fingerprint(string path){using(var sha=SHA256.Create())using(var f=File.OpenRead(path))return sha.ComputeHash(f);}
 public static List<string> Update(string template,string connection,string prefix,List<DbInfo> dbs){return Replace(template,stage=>Generate(template,stage,connection,prefix,dbs));}
 // Kaynaga dokunmadan yeni dosya yazar; once gecici dosyaya uretir, basariliysa hedefe kopyalar.
 public static List<string> SaveNew(string output,Func<string,List<string>> generate){output=Path.GetFullPath(output);string stage=Path.Combine(Path.GetDirectoryName(output),"."+Path.GetFileNameWithoutExtension(output)+"_"+Guid.NewGuid().ToString("N")+".tmp.xlsx");
  try{var report=generate(stage);File.Copy(stage,output,true);return report;}finally{if(File.Exists(stage))File.Delete(stage);}}
 // Gecici dosyaya uretir; ekleme varsa ve kaynak degismediyse yerinde degistirir, eskisini .bak olarak saklar.
 public static List<string> Replace(string template,Func<string,List<string>> generate){
  template=Path.GetFullPath(template);byte[] before=Fingerprint(template);string stage=Path.Combine(Path.GetDirectoryName(template),"."+Path.GetFileNameWithoutExtension(template)+"_"+Guid.NewGuid().ToString("N")+".tmp.xlsx");
  try{var report=generate(stage);if(!report.Any(r=>r.Contains(";ADD;")))return report;
   if(!before.SequenceEqual(Fingerprint(template)))throw new Exception("The Excel file was changed by another application during the run. Try again.");
   File.Replace(stage,template,template+".bak");return report;
  }finally{if(File.Exists(stage))File.Delete(stage);}
 }
 internal static string Csv(DbInfo db,string state,string detail){Func<string,string> q=s=>"\""+(s??"").Replace("\"","\"\"")+"\"";return string.Join(";",new[]{q(db.Plc),db.Number.ToString(),q(db.Name),state,q(detail)});}
}
}
