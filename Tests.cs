using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace TiaWincc {
static class Tests {
 public static void Run(string template){if(template==null)throw new Exception("Self-test için WinCC tag exportu yolu gerekli.");
  if(ConvertTags.TagName("ph1DB","LINE-1")!="LINE-1Ph1"||ConvertTags.TagName("LINE-1orp1DB","LINE-1")!="LINE-1Orp1"||ConvertTags.TagName("Blower_DB","P-")!="P-Blower"||ConvertTags.TagName("circulationPump1db","")!="CirculationPump1"||ConvertTags.TagName("DbInternalValue","P-")!="P-DbInternalValue")throw new Exception("Tag naming test failed");
  var sta=new StaWorker();int owner=0;string threadError=null;var first=new System.Threading.ManualResetEvent(false);var second=new System.Threading.ManualResetEvent(false);
  sta.Post(()=>{try{sta.VerifyAccess();owner=System.Threading.Thread.CurrentThread.ManagedThreadId;if(System.Threading.Thread.CurrentThread.GetApartmentState()!=System.Threading.ApartmentState.STA)throw new Exception("Worker is not STA");}catch(Exception e){threadError=e.Message;}finally{first.Set();}});
  if(!first.WaitOne(5000))throw new Exception("STA first task timeout");
  sta.Post(()=>{try{sta.VerifyAccess();if(System.Threading.Thread.CurrentThread.ManagedThreadId!=owner)throw new Exception("STA owner changed between jobs");}catch(Exception e){threadError=e.Message;}finally{second.Set();}});
  if(!second.WaitOne(5000)||threadError!=null)throw new Exception("STA lifetime test: "+threadError);
  bool rejected=false;try{sta.VerifyAccess();}catch(InvalidOperationException){rejected=true;}if(!rejected)throw new Exception("Foreign thread was accepted");
  var snapshot=new BlockRef{Plc="PLC",Name="DB_Test",Number=123,Layout="Standard",Block=null};if(!snapshot.ToString().Contains("DB123"))throw new Exception("UI snapshot read test failed");sta.Complete();
  string dir=Path.Combine(Path.GetTempPath(),"TiaWinccTest_"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(dir);
  string xml=Path.Combine(dir,"standard.xml");File.WriteAllText(xml,"<Document><SW.Blocks.GlobalDB><AttributeList><Name>NewDigitalTest</Name><Number>9876</Number><MemoryLayout>Standard</MemoryLayout><Interface><Sections><Section Name=\"Static\"><Member Name=\"inputFlags\" Datatype=\"DWord\"/><Member Name=\"controlFlags\" Datatype=\"Word\"/><Member Name=\"status\" Datatype=\"Word\"/></Section></Sections></Interface></AttributeList></SW.Blocks.GlobalDB></Document>");var info=ConvertTags.Parse(xml,"TEST");if(info.Error!=null||info.Fields.Count!=3||info.Fields[2].Bit!=48)throw new Exception("Standard XML parser test failed");
  var optimized=new DbInfo{Plc="TEST",Name="OptimizedTest",Layout="Optimized",Number=9877,Error="Optimized DB"};var bad=new DbInfo{Plc="TEST",Name="WrongOffset",Layout="Standard",Number=9878,Fields=new List<Field>{new Field{Name="status",Type="word",Bit=16}}};
  string output=Path.Combine(dir,"out.xlsx");var report=ConvertTags.Generate(template,output,"LINE04","LINE04",new List<DbInfo>{info,optimized,bad});File.WriteAllLines(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"selftest_diagnostic.txt"),report);var original=new Book(template);var updated=new Book(output);var roots=updated.Rows("Structure tags");var tags=updated.Rows("Tags");if(roots.Count!=original.Rows("Structure tags").Count+1)throw new Exception("Structure count test failed");if(tags.Count!=original.Rows("Tags").Count+1)throw new Exception("Tag count test failed");var nr=tags.Single(t=>t["Name"]=="LINE04NewDigitalTest.status");if(nr["Address"]!="DB9876,DBW6")throw new Exception("DB address test failed");
  var oldRows=original.Rows("Tags");var newRows=updated.Rows("Tags");for(int i=0;i<oldRows.Count;i++)foreach(var p in oldRows[i])if(newRows[i][p.Key]!=p.Value)throw new Exception("Existing data changed");if(report.Count(r=>r.Contains(";HELD;"))!=2)throw new Exception("Held count failed");string repeated=Path.Combine(dir,"repeat.xlsx");ConvertTags.Generate(output,repeated,"LINE04","LINE04",new List<DbInfo>{info});if(new Book(repeated).Rows("Tags").Count!=tags.Count)throw new Exception("Duplicate created");
  var bulk=Enumerable.Range(0,200).Select(i=>new DbInfo{Plc="TEST",Name="BulkDigital"+i,Layout="Standard",Number=10000+i,Fields=info.Fields}).ToList();string bulkPath=Path.Combine(dir,"bulk.xlsx");ConvertTags.Generate(template,bulkPath,"LINE04","LINE04",bulk);var bulkBook=new Book(bulkPath);if(bulkBook.Rows("Structure tags").Count!=original.Rows("Structure tags").Count+200||bulkBook.Rows("Tags").Count!=oldRows.Count+200)throw new Exception("200 DB batch test failed");
  File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"selftest_result.txt"),"PASS: persistent STA owner across tasks, foreign-thread rejection, UI snapshots without Openness access; Standard XML read, exact template offsets, 1 root+1 member, 2 held cases, original data preserved, repeat adds zero; 200 synthetic DBs batch test passed.\r\n"+dir);Console.WriteLine("PASS "+dir);
 }
 // Siemens HMI DiscreteAlarms: kurallar, mevcut tag+bit atlama, ID devami, eski satirlarin korunmasi, tekrar calistirmada sifir ekleme.
 public static void RunHmi(string template){string dir=Path.Combine(Path.GetTempPath(),"TiaHmiTest_"+Guid.NewGuid().ToString("N"));Directory.CreateDirectory(dir);RunHmiCore(template,dir);RunWeintek(dir);File.WriteAllText(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"selftest_hmi_result.txt"),"PASS HMI\r\n"+dir);Console.WriteLine("PASS HMI "+dir);}
 // Weintek: digital atRed, controlFlex (mutlak ofset), analog (goreli ofset, bit 9), optimized (adres yok) -> HELD. weintek.xls dis okuyucuyla da kontrol edilir.
 static void RunWeintek(string dir){
  Func<string,int,string,string> off=(name,bits,inner)=>"<Member Name=\""+name+"\" Datatype=\""+(inner==null?"Bool":"Struct")+"\">"+(bits<0?"":"<AttributeList><IntegerAttribute Name=\"Offset\">"+bits+"</IntegerAttribute></AttributeList>")+(inner??"")+"</Member>";
  Func<string,int,string,string,DbInfo> db=(name,number,folder,members)=>{string p=Path.Combine(dir,"w_"+name+".xml");File.WriteAllText(p,"<Document><SW.Blocks.InstanceDB><AttributeList><Name>"+name+"</Name><Number>"+number+"</Number><MemoryLayout>Standard</MemoryLayout><Interface><Sections><Section Name=\"Static\">"+members+"</Section></Sections></Interface></AttributeList></SW.Blocks.InstanceDB></Document>");var i=ConvertTags.Parse(p,"TEST");i.PlcName="PLC_1";i.Folder=folder;return i;};
  var analogFault=string.Concat(new[]{"sensorFault","HH","H","L","LL"}.Select((n,i)=>off(n,i,null)))+off("constantValue",9,null);
  var dbs=new List<DbInfo>{db("drumEmergencyDB",4,"DB.digital",off("atRed",32,null)),db("circulationDutyDB",21,"DB.controlFlex",off("fault",128,off("trip",128,null)+off("feedBack",129,null))),
   db("ocs1OrpInDB",44,"DB.analog",off("fault",480,analogFault)),db("optimizedDB",70,"DB.digital",off("atRed",-1,null)),db("generalDB",34,"DB.general",off("other",0,null)),db("drumDB",34,"DB.general","<Member Name=\"washFaultStatus\" Datatype=\"Word\"><AttributeList><IntegerAttribute Name=\"Offset\">480</IntegerAttribute></AttributeList></Member>")};dbs.Last().InstanceOfName="Drum";
  string xls=Path.Combine(dir,"weintek.xls");var report=WeintekAlarms.Generate(xls,"Siemens S7-1200/S7-1500",dbs);File.WriteAllLines(Path.Combine(dir,"weintek_report.csv"),report);
  if(report.Count(r=>r.Contains(";ADD;"))!=4||report.Count(r=>r.Contains(";HELD;"))!=2||!report.Last().Contains("10 new Weintek"))throw new Exception("Weintek counts: "+string.Join(" / ",report));
  if(WeintekAlarms.Address(40,61*8+1)!="DBnBit-4000611"||WeintekAlarms.Address(4,32)!="DBnBit-400040"||WeintekAlarms.Address(21,129)!="DBnBit-2100161")throw new Exception("Weintek address format");if(HmiAlarms.Human("pH")!="pH"||HmiAlarms.Human("pHLevel")!="pH Level"||HmiAlarms.Human("tankLevel")!="Tank Level"||HmiAlarms.Human("TT_HexIn")!="TT Hex In")throw new Exception("Human names");if(WeintekAlarms.WordAddress(34,480)!="DBn-340060")throw new Exception("Weintek word address");
  // read back own .xls, merge with it (nothing new), push off
  var back=SheetRead.Rows(xls);if(back.Count!=12||back[1][0]!="Category"||back[0][0]!="VERSION")throw new Exception("Weintek read-back: "+back.Count);
  string merged=Path.Combine(dir,"weintek_merged.xls");var again=WeintekAlarms.Generate(merged,"Siemens S7-1200/S7-1500",dbs,xls,false);
  if(SheetRead.Rows(merged).Count!=12||again.Any(r=>r.Contains(";ADD;"))||again.Count(r=>r.Contains(";SKIP;"))!=4)throw new Exception("Weintek merge: "+string.Join(" / ",again));
  string nopush=Path.Combine(dir,"weintek_nopush.xls");WeintekAlarms.Generate(nopush,"Siemens S7-1200/S7-1500",dbs,null,false);var np=SheetRead.Rows(nopush);int pc=Array.IndexOf(np[1],"Push Notification");if(pc<0||np[2][pc]!="False"||back[2][pc]!="True")throw new Exception("Weintek push column");
  // in-place update: file with the first DB only, then all DBs -> same file has all 10 alarms + .bak
  string part=Path.Combine(dir,"weintek_part.xls");WeintekAlarms.Generate(part,"Siemens S7-1200/S7-1500",dbs.Take(1).ToList());int partRows=SheetRead.Rows(part).Count;
  ConvertTags.Replace(part,stage=>WeintekAlarms.Generate(stage,"Siemens S7-1200/S7-1500",dbs,part));if(partRows>=12||SheetRead.Rows(part).Count!=12||!File.Exists(part+".bak"))throw new Exception("Weintek in-place update");
  // data log: Analog value (Real at byte 8) -> address DB + 4-digit byte; second run with the file skips it
  var adb=db("ocs1OrpLogDB",44,"DB.analog","<Member Name=\"value\" Datatype=\"Real\"><AttributeList><IntegerAttribute Name=\"Offset\">64</IntegerAttribute></AttributeList></Member>");adb.InstanceOfName="Analog";
  string logx=Path.Combine(dir,"datalog.xlsx");var lr=WeintekDataLog.Generate(logx,"Siemens S7-1200/S7-1500",new List<DbInfo>{adb,dbs[0]},null);var lrows=SheetRead.Rows(logx);
  if(lr.Count(r=>r.Contains(";ADD;"))!=1||lr.Count(r=>r.Contains(";HELD;"))!=1||lrows.Count!=12||lrows[0][0]!="Version: 4"||lrows[1][1]!="ocs1OrpLog"||lrows[4][6]!="440008"||lrows[4][3]!="PLC_1.Blocks.DB.analog.ocs1OrpLogDB.value"||lrows[6][2]!="Ocs1 Orp Log"||lrows[10][3]!="ocs1OrpLog")throw new Exception("Weintek data log: "+string.Join(" / ",lr));
  string log2=Path.Combine(dir,"datalog2.xlsx");var lr2=WeintekDataLog.Generate(log2,"Siemens S7-1200/S7-1500",new List<DbInfo>{adb},logx);if(lr2.Count(r=>r.Contains(";SKIP;"))!=1||SheetRead.Rows(log2).Count!=12)throw new Exception("Weintek data log merge");
  var m=WeintekAlarms.Members(Path.Combine(dir,"w_ocs1OrpInDB.xml"));if(m["fault.constantValue"].Item2!=489||m["fault.sensorFault"].Item2!=480)throw new Exception("Weintek relative offset");
 }
 static void RunHmiCore(string template,string dir){
  // Without a TIA export at hand, seed one: empty TIA-format file + one Analog DB with 6 alarms.
  if(template==null||!File.Exists(template)){string seedEmpty=Path.Combine(dir,"seed_empty.xlsx");template=Path.Combine(dir,"seed.xlsx");HmiAlarms.CreateEmpty(seedEmpty);
   string x=Path.Combine(dir,"seedDB.xml");File.WriteAllText(x,"<Document><SW.Blocks.InstanceDB><AttributeList><InstanceOfName>Analog</InstanceOfName><MemoryLayout>Standard</MemoryLayout><Name>seedDB</Name><Number>1</Number><Interface><Sections><Section Name=\"Static\"><Member Name=\"alarm\" Datatype=\"Word\"/></Section></Sections></Interface></AttributeList></SW.Blocks.InstanceDB></Document>");
   HmiAlarms.Generate(seedEmpty,template,new List<DbInfo>{ConvertTags.Parse(x,"TEST")});}
  Func<string,string,string,string,string,DbInfo> db=(name,fb,member,type,layout)=>{string p=Path.Combine(dir,name+".xml");File.WriteAllText(p,"<Document><SW.Blocks."+(fb==null?"GlobalDB":"InstanceDB")+"><AttributeList>"+(fb==null?"":"<InstanceOfName>"+fb+"</InstanceOfName>")+"<MemoryLayout>"+layout+"</MemoryLayout><Name>"+name+"</Name><Number>"+(500+name.Length)+"</Number><Interface><Sections><Section Name=\"Static\"><Member Name=\""+member+"\" Datatype=\""+type+"\"/></Section></Sections></Interface></AttributeList></SW.Blocks."+(fb==null?"GlobalDB":"InstanceDB")+"></Document>");return ConvertTags.Parse(p,"TEST");};
  var dbs=new List<DbInfo>{db("tankLevelDB","Analog","alarm","Word","Optimized"),db("odtPressureDB","Analog","alarm","Word","Optimized"),db("pumpDB","ControlFlex","alarm","UInt","Standard"),db("operationLogs",null,"w1","Word","Standard"),db("badStatusDB","DigitalStatus","status","Bool","Standard")};
  string output=Path.Combine(dir,"hmi_out.xlsx");var report=HmiAlarms.Generate(template,output,dbs);File.WriteAllLines(Path.Combine(dir,"hmi_report.csv"),report);
  var oldRows=new Book(template,1).Rows("DiscreteAlarms");var rows=new Book(output,1).Rows("DiscreteAlarms");var want=new HashSet<string>(new[]{0,1,2,3,4,9}.SelectMany(b=>new[]{"tankLevelDB_alarm|"+b,"odtPressureDB_alarm|"+b}).Concat(new[]{0,1,2}.Select(b=>"pumpDB_alarm|"+b)));int already=oldRows.Count(r=>want.Contains(r["Trigger tag"]+"|"+r["Trigger bit"]));
  if(rows.Count!=oldRows.Count+want.Count-already)throw new Exception("HMI row count: "+rows.Count);
  for(int i=0;i<oldRows.Count;i++)foreach(var p in oldRows[i])if(rows[i][p.Key]!=p.Value)throw new Exception("HMI existing data changed");
  int maxOld=oldRows.Max(r=>int.Parse(r["ID"]));if(rows.Skip(oldRows.Count).Select((r,i)=>int.Parse(r["ID"])!=maxOld+1+i).Any(x=>x))throw new Exception("HMI ID sequence");
  var ll=rows.Single(r=>r["Trigger tag"]=="tankLevelDB_alarm"&&r["Trigger bit"]=="4");if(ll["Name"]!="tankLevelLL"||ll["Class"]!="Errors"||!ll.Values.Contains("Tank Level Low Low Level."))throw new Exception("HMI analog rule");
  var cf=rows.Single(r=>r["Trigger tag"]=="odtPressureDB_alarm"&&r["Trigger bit"]=="9");if(cf["Name"]!="odtPressureConstFault"||!cf.Values.Contains("Odt Pressure Constant Value Fault."))throw new Exception("HMI analog bit 9");
  if(rows.Count(r=>r["Trigger tag"]=="pumpDB_alarm")!=3||rows.Count(r=>r["Trigger tag"]=="odtPressureDB_alarm")!=6)throw new Exception("HMI controlFlex/existing bits");
  if(report.Count(r=>r.Contains(";HELD;"))!=2||report.Count(r=>r.Contains(";ADD;")||r.Contains(";SKIP;"))!=3)throw new Exception("HMI held/add count");
  string again=Path.Combine(dir,"hmi_again.xlsx");if(HmiAlarms.Generate(output,again,dbs).Any(r=>r.Contains(";ADD;")))throw new Exception("HMI duplicate created");
  // Sablonsuz: bos Excel TIA exportuyla ayni basliklara sahip olmali, ID 1'den baslamali.
  string empty=Path.Combine(dir,"hmi_empty.xlsx"),fresh=Path.Combine(dir,"hmi_fresh.xlsx");HmiAlarms.CreateEmpty(empty);
  if(!new Book(template,1).Headers("DiscreteAlarms").SequenceEqual(new Book(empty,1).Headers("DiscreteAlarms")))throw new Exception("HMI empty headers differ from TIA export");
  HmiAlarms.Generate(empty,fresh,dbs);var freshRows=new Book(fresh,1).Rows("DiscreteAlarms");if(freshRows.Count!=15||freshRows[0]["ID"]!="1"||freshRows[14]["ID"]!="15")throw new Exception("HMI fresh file: "+freshRows.Count);
  string saved=Path.Combine(dir,"hmi_saved.xlsx");File.WriteAllText(saved,"eski");ConvertTags.SaveNew(saved,stage=>HmiAlarms.Generate(empty,stage,dbs));if(new Book(saved,1).Rows("DiscreteAlarms").Count!=15)throw new Exception("SaveNew overwrite");
 }
}
}
