using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace TiaWincc {
// TIA Portal HMI (Comfort/Unified) "DiscreteAlarms" Excel exportuna, secilen DB'lerin FB tipine gore alarm satiri ekler.
public static class HmiAlarms {
 const string Sheet="DiscreteAlarms",None="<No value>";
 public class Rule {public int Bit;public string Suffix,Text,Class,Info,Requires;}
 static Rule Req(Rule r,string member){r.Requires=member;return r;}
 static Rule R(int bit,string suffix,string text,string cls,string info){return new Rule{Bit=bit,Suffix=suffix,Text=text,Class=cls,Info=info};}
 const string Sensor="4-20mA signal is out of range or lost. Check sensor power supply, cable integrity, and PLC analog input module.";
 // WinCC_Alarm_Uretici_V2 ile ayni FB -> uye/bit kurallari.
 public static Tuple<string,Rule[]> RulesFor(string fb){switch((fb??"").ToLowerInvariant()){
  case "analog":return Tuple.Create("alarm",new[]{R(0,"SensFault","Sensor Fault","Errors",Sensor),R(1,"HH","High High Level","Errors","Level is above the high high setpoint."),R(2,"H","High Level","Warnings","Level is above the high setpoint."),R(3,"L","Low Level","Warnings","Level dropped below the low setpoint."),R(4,"LL","Low Low Level","Errors","Level dropped below the low low setpoint."),Req(R(9,"ConstFault","Constant Value Fault","Errors","Sensor value has not changed within the monitoring time. Check the sensor and its wiring."),"fault.constantValue")});
  case "controlflex":return Tuple.Create("alarm",new[]{R(0,"Trip","Trip","Errors",null),R(1,"Feedback","Feedback","Errors","Run command sent but no feedback received."),R(2,"WorkTime","Working Time Fault","Errors","Working hours reached the set limit. Service the motor and reset the counter.")});
  case "controlflexvfd":return Tuple.Create("alarm",new[]{R(0,"Trip","Trip","Errors",null),R(1,"Feedback","Feedback","Errors","Run command sent but no feedback received.")});
  case "valve":return Tuple.Create("alarm",new[]{R(0,"NotClosed","Not Closed","Errors","Close command active but the closed limit switch is not reached."),R(1,"NotOpened","Not Opened","Errors","Open command active but the opened limit switch is not reached."),R(2,"BothLimits","Both Limit Switches Active","Errors","Opened and closed limit switches are active at the same time. Check the switches.")});
  case "drum":return Tuple.Create("washFaultStatus",new[]{R(0,"Overwash","Overwash Fault","Errors","Washing repeated too many times in a row while the water level sensor stays active.")});
  case "jumo":return Tuple.Create("alarm",new[]{R(0,"ComFault","Communication Fault","Errors","No data change from the Jumo device for 60 s. Check the Modbus TCP connection.")});
  case "probechange":return Tuple.Create("status",new[]{R(0,"","Probe Change Time Expired","Errors","Probe change interval reached. Replace the probe and reset the counter.")});
  case "digitalstatus":return Tuple.Create("status",new[]{R(0,"","","Errors",null)});
  case "maintanence":return Tuple.Create("alarm",new[]{R(0,"","Maintenance Time Expired","Errors","Scheduled maintenance interval reached.")});
 }return null;}
 public static string Base(string dbName){string s=(dbName??"").Trim();if(s.EndsWith("DB",StringComparison.OrdinalIgnoreCase)&&s.Length>2)s=s.Substring(0,s.Length-2).TrimEnd('_').TrimEnd();return s.Length==0?dbName:s;}
 public static string Human(string s){s=Regex.Replace(s,"(?<=[a-z0-9]{2})(?=[A-Z])"," ");s=Regex.Replace(s,"([A-Z])([A-Z][a-z])","$1 $2");s=Regex.Replace(s,@"[_\s]+"," ").Trim();return s.Length==0||(s.Length>1&&char.IsUpper(s[1]))?s:char.ToUpperInvariant(s[0])+s.Substring(1);}
 // DB XML'inden uyenin gercek adini ve tipini okur; HMI sembolik baglandigi icin Optimized DB de kabul edilir.
 static XElement Member(DbInfo db,string member){if(db.XmlPath==null)throw new Exception(db.Error??"No DB XML.");var d=XDocument.Load(db.XmlPath);
  return d.Descendants().Where(x=>x.Name.LocalName=="Section"&&x.Parent!=null&&x.Parent.Name.LocalName=="Sections"&&x.Parent.Parent!=null&&x.Parent.Parent.Name.LocalName=="Interface").SelectMany(s=>s.Elements().Where(m=>m.Name.LocalName=="Member")).FirstOrDefault(m=>string.Equals((string)m.Attribute("Name"),member,StringComparison.OrdinalIgnoreCase));}
 static string Key(string tag,string bit){return (tag??"").ToLowerInvariant()+"|"+(bit??"").Trim();}
 static string Unique(string name,HashSet<string> names){if(!names.Contains(name))return name;int k=1;while(names.Contains(name+"_"+k))k++;return name+"_"+k;}
 public static readonly string[] Headers={"ID","Name","Alarm text [en-US], Alarm text","FieldInfo [Alarm text]","Class","Trigger tag","Trigger bit","Acknowledgement tag","Acknowledgement bit","PLC acknowledgement tag","PLC acknowledgement bit","Group","Report","Info text [en-US], Info text"};
 // TIA V21 Discrete alarms exportuyla ayni yapida bos Excel (TIA_Version ozelligi dahil).
 public static void CreateEmpty(string path){
  const string ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main",rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships",pkg="http://schemas.openxmlformats.org/package/2006/relationships",ct="application/vnd.openxmlformats-officedocument.";
  var head=string.Concat(Headers.Select((h,i)=>"<c r=\""+(char)('A'+i)+"1\" t=\"inlineStr\"><is><t>"+System.Security.SecurityElement.Escape(h)+"</t></is></c>"));
  var parts=new Dictionary<string,string>{
   {"[Content_Types].xml","<?xml version=\"1.0\" encoding=\"utf-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\""+ct+"spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\""+ct+"spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/sharedStrings.xml\" ContentType=\""+ct+"spreadsheetml.sharedStrings+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\""+ct+"spreadsheetml.styles+xml\"/><Override PartName=\"/docProps/custom.xml\" ContentType=\""+ct+"custom-properties+xml\"/></Types>"},
   {"_rels/.rels","<?xml version=\"1.0\" encoding=\"utf-8\"?><Relationships xmlns=\""+pkg+"\"><Relationship Id=\"rId1\" Type=\""+rel+"/officeDocument\" Target=\"xl/workbook.xml\"/><Relationship Id=\"rId2\" Type=\""+rel+"/custom-properties\" Target=\"docProps/custom.xml\"/></Relationships>"},
   {"docProps/custom.xml","<?xml version=\"1.0\" encoding=\"utf-8\"?><Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"TIA_Version\"><vt:lpwstr>1.1</vt:lpwstr></property></Properties>"},
   {"xl/workbook.xml","<?xml version=\"1.0\" encoding=\"utf-8\"?><workbook xmlns=\""+ns+"\" xmlns:r=\""+rel+"\"><sheets><sheet name=\""+Sheet+"\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"},
   {"xl/_rels/workbook.xml.rels","<?xml version=\"1.0\" encoding=\"utf-8\"?><Relationships xmlns=\""+pkg+"\"><Relationship Id=\"rId1\" Type=\""+rel+"/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\""+rel+"/styles\" Target=\"styles.xml\"/><Relationship Id=\"rId3\" Type=\""+rel+"/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>"},
   {"xl/worksheets/sheet1.xml","<?xml version=\"1.0\" encoding=\"utf-8\"?><worksheet xmlns=\""+ns+"\"><sheetData><row r=\"1\">"+head+"</row></sheetData></worksheet>"},
   {"xl/sharedStrings.xml","<?xml version=\"1.0\" encoding=\"utf-8\"?><sst xmlns=\""+ns+"\" count=\"0\" uniqueCount=\"0\"/>"},
   {"xl/styles.xml","<?xml version=\"1.0\" encoding=\"utf-8\"?><styleSheet xmlns=\""+ns+"\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"}};
  using(var z=System.IO.Compression.ZipFile.Open(path,System.IO.Compression.ZipArchiveMode.Create))foreach(var p in parts)using(var w=new System.IO.StreamWriter(z.CreateEntry(p.Key).Open(),new System.Text.UTF8Encoding(false)))w.Write(p.Value);
 }
 public static List<string> Generate(string template,string output,List<DbInfo> dbs){
  var w=new Book(template,1);w.Numeric.UnionWith(new[]{"ID","Trigger bit","Acknowledgement bit","PLC acknowledgement bit"});
  var h=w.Headers(Sheet);string textCol=h.FirstOrDefault(x=>x!=null&&x.StartsWith("Alarm text",StringComparison.Ordinal)),infoCol=h.FirstOrDefault(x=>x!=null&&x.StartsWith("Info text",StringComparison.Ordinal));
  foreach(var c in new[]{"ID","Name","Class","Trigger tag","Trigger bit"})if(!h.Contains(c))throw new Exception("HMI alarm Excel is missing column: "+c+". Export the Discrete alarms table from TIA.");
  if(textCol==null)throw new Exception("HMI alarm Excel has no 'Alarm text' column.");
  var rows=w.Rows(Sheet);var keys=new HashSet<string>(rows.Select(r=>Key(Book.Get(r,"Trigger tag"),Book.Get(r,"Trigger bit"))));
  var names=new HashSet<string>(rows.Select(r=>Book.Get(r,"Name")).Where(n=>n!=null),StringComparer.OrdinalIgnoreCase);
  int id=rows.Select(r=>{int v;return int.TryParse(Book.Get(r,"ID"),out v)?v:0;}).DefaultIfEmpty(0).Max();
  var added=new List<Dictionary<string,string>>();var report=new List<string>{"PLC;DB;Name;Status;Detail"};
  foreach(var db in dbs){try{
    if(db.XmlPath==null)throw new Exception(db.Error??"No DB XML.");var rule=RulesFor(db.InstanceOfName);if(rule==null)throw new Exception("No alarm rule for DB type: "+(db.InstanceOfName??"global DB"));
    var m=Member(db,rule.Item1);if(m==null)throw new Exception("DB has no '"+rule.Item1+"' member.");
    string type=ConvertTags.Canon((string)m.Attribute("Datatype"));if(type!="word"&&type!="uint"&&type!="int")throw new Exception(rule.Item1+" member is not 16-bit ("+type+").");
    string tag=db.Name+"_"+(string)m.Attribute("Name"),b=Base(db.Name);int n=0,skip=0;var all=WeintekAlarms.Members(db.XmlPath);bool hasFault=all.Keys.Any(k=>k.StartsWith("fault.",StringComparison.OrdinalIgnoreCase));
    foreach(var r in rule.Item2){if(r.Requires!=null&&hasFault&&!all.ContainsKey(r.Requires))continue;if(keys.Contains(Key(tag,r.Bit.ToString()))){skip++;continue;}string name=Unique(b+r.Suffix,names);
     var row=new Dictionary<string,string>{{"ID",(++id).ToString()},{"Name",name},{textCol,Human(b)+(r.Text.Length>0?" "+r.Text:"")+"."},{"FieldInfo [Alarm text]",""},{"Class",r.Class},{"Trigger tag",tag},{"Trigger bit",r.Bit.ToString()},{"Acknowledgement tag",None},{"Acknowledgement bit","0"},{"PLC acknowledgement tag",None},{"PLC acknowledgement bit","0"},{"Group",None},{"Report","True"}};
     if(infoCol!=null)row[infoCol]=r.Info??None;added.Add(row);keys.Add(Key(tag,r.Bit.ToString()));names.Add(name);n++;}
    report.Add(ConvertTags.Csv(db,n>0?"ADD":"SKIP",tag+" / "+n+" new alarms, "+skip+" existing / FB: "+db.InstanceOfName));
   }catch(Exception e){report.Add(ConvertTags.Csv(db,"HELD",e.Message));}}
  w.Append(Sheet,added);w.Save(output);if(new Book(output,1).Rows(Sheet).Count!=rows.Count+added.Count)throw new Exception("Output row check failed.");
  report.Add(";;;SUMMARY;"+added.Count+" new HMI alarms");return report;
 }
}
}
