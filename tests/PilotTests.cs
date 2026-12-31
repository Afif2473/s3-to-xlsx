using System;
using System.IO;
using System.Text;
using System.Linq;
using Sales;
class PilotTests {
    static void Check(bool ok,string what) {if(!ok) throw new Exception(what); Console.WriteLine("PASS "+what);}
    static Data Csv(string raw) {return Reader.Parse(new MemoryStream(Encoding.UTF8.GetBytes(raw)),null,null);}
    static void Reject(Action action,string expected) {
        try {action();} catch(InvalidDataException e) {Check(e.Message.Contains(expected),expected);return;}
        throw new Exception("Expected rejection: "+expected);
    }
    [STAThread]
    static int Main(string[] args) {
        if(args.Length==2 && args[0]=="--live-offer") {
            return LiveReport.Request(Guid.ParseExact(args[1],"N").ToString("N"),new DateTime(2026,12,17),false);
        }
        if(args.Length==1 && args[0]=="--live-test") {
            dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            try {app.Visible=false;app.DisplayAlerts=false;LockedExcel((object)app);}
            catch(Exception e) {Console.WriteLine(e);return 1;}
            finally {app.Quit();}
            return 0;
        }
        if(args.Length==1 && args[0]=="--credential-test") {
            var entry=AutomationCredential.NewTestEntry();
            var fake=new Login{Id="synthetic",Secret=Guid.NewGuid().ToString(),Token=Guid.NewGuid().ToString()};
            try {
                Check(entry.Read()==null,"new test credential absent");
                entry.Save(fake);
                var read=entry.Read();
                Check(read.Id==fake.Id && read.Secret==fake.Secret && read.Token==fake.Token,"automation vault round trip");
                fake.Secret=Guid.NewGuid().ToString();
                fake.Token=null;
                entry.Save(fake);
                Check(entry.Read().Secret==fake.Secret && entry.Read().Token=="","rotation removes previous token");
                Reject(()=>entry.Save(new Login{Id="synthetic",Secret=new string('x',2600)}),"storage limits");
                Check(entry.Read().Secret==fake.Secret,"oversized update preserves existing entry");
            } finally {entry.Forget();}
            Check(entry.Read()==null,"temporary credential deleted");
            return 0;
        }
        if(args.Length==1 && args[0]=="--disabled-task-test") {
            var task=new DailyTask(Path.Combine(Path.GetDirectoryName(typeof(PilotTests).Assembly.Location),"Sales.Runner.exe"),
                " Test "+Guid.NewGuid().ToString("N"));
            try {
                Check(task.Status()=="No daily task","no previous test task");
                task.Register("2099-01-01T03:10:00+08:00",Guid.NewGuid().ToString("N"),false);
                Check(task.Status()=="Task disabled","disabled per-user task registered");
                task.Register("2099-01-01T04:00:00",Guid.NewGuid().ToString("N"),false);
                Check(task.Status()=="Task disabled","disabled task updated");
            } finally {task.Remove();}
            Check(task.Status()=="No daily task","test task removed");
            return 0;
        }
        try {Run(args);return 0;}
        catch(Exception error) {Console.Error.WriteLine(error);return 1;}
    }
    static Data Raw(string csv) {
        return Reader.ParseText(new MemoryStream(Encoding.UTF8.GetBytes(csv)));
    }
    static void Mapping() {
        var raw=Raw("ID,Amount,SaleDate\n123,10.50,2026-12-17\nA01,1,2026-12-17");
        ColumnMap map;
        using(var editor=new ColumnEditor(raw,null,true)) {
            editor.Grid.Rows[0].Cells[3].Value="Text";
            editor.Grid.Rows[1].Cells[2].Value="Revenue";
            editor.Grid.Rows[1].Cells[3].Value="Number";
            editor.Grid.CurrentCell=editor.Grid.Rows[1].Cells[2];
            editor.MoveRow(-1);
            map=editor.ReadMap();
        }
        Data first=map.Apply(raw);
        Check(first.Headers.SequenceEqual(new[]{"Revenue","ID","SaleDate"}) &&
            (double)first.Values[0,0]==10.5 && (string)first.Values[0,1]=="123" &&
            (string)first.Values[1,1]=="A01","editor reorders and renames before type conversion");
        Data other=map.Apply(Raw("SaleDate,ID,Amount\n2026-12-17,00123,15"));
        Check((double)other.Values[0,0]==15 && (string)other.Values[0,1]=="00123","mapping follows headers after reorder");
        Reject(()=>map.Apply(Raw("SaleDate,ID\n2026-12-17,7")),"Missing required CSV column Amount");
        Reject(()=>map.Apply(Raw("SaleDate,ID,Amount,Extra\n2026-12-17,7,1,2")),"Unexpected CSV columns");
        Reject(()=>map.Apply(Raw("SaleDate,ID,Amount\n2026-12-17,7,1\n2026-12-17,8,bad")),"Record 3, column Amount");
        Reject(()=>map.Apply(Raw("SaleDate,ID,Amount\n2026-12-17,7,00123")),"Use Text");
        Reject(()=>new ColumnMap(map.Source,new[]{"X","x","Date"},map.Types),"distinct");
    }
    static void Preferences() {
        string file=Path.Combine(Path.GetTempPath(),"DailySource-"+Guid.NewGuid()+".txt");
        try {
            using(var picker=new SourcePicker(ImportMode.Daily,file)) {
                picker.ShowBuckets(new[]{new[]{"sales-test","us-east-1"}});
                picker.ShowFiles(new[]{"daily/2026-12-19.csv"});
                picker.SalesDay.Value=new DateTime(2026,12,19);
                picker.SelectDaily(picker.Tree.Nodes[0].Nodes[0]);
                Reject(()=>picker.SaveFolder(),"Select a folder");
                picker.SelectDaily(picker.Tree.Nodes[0]);
                Check(!File.Exists(file),"folder selection alone saves nothing");
                picker.SaveFolder();
                picker.Controls.OfType<System.Windows.Forms.TextBox>().Single(t=>t.Text=="SaleDate").Text="BusinessDate";
                picker.SaveFolder();
                Check(File.ReadAllLines(file).SequenceEqual(new[]{"sales-test","us-east-1","daily/","BusinessDate"}),
                    "only bucket, region, folder and date header persisted");
                picker.SaveMap(new ColumnMap(new[]{"Total","BusinessDate"},new[]{"Revenue","Day"},new[]{"Number","Auto"}));
                picker.SaveFolder();
            }
            using(var picker=new SourcePicker(ImportMode.Daily,file)) {
                Check(picker.Route==null && picker.Sources.Length==0 && picker.Credentials.Id=="" &&
                    picker.Credentials.Secret=="" && picker.Credentials.Token=="","no automatic requests or credentials restored");
                picker.SalesDay.Value=new DateTime(2026,12,17);
                picker.LoadSaved(s=>new[]{s.Prefix+"dec/2026-12-17.csv"});
                Check(picker.Route.DateColumn=="BusinessDate" && picker.RegionCode=="us-east-1" &&
                    picker.Sources.Single()=="s3://sales-test/daily/dec/2026-12-17.csv","new day from saved folder");
                var raw=Raw("BusinessDate,Total\n2026-12-17,55");
                picker.Route.Validate(raw);
                picker.Display(picker.ActiveMap.Apply(raw));
                Check(picker.Ready.Headers[0]=="Revenue" && (double)picker.Ready.Values[0,0]==55,"saved mapping reused after reopen");
                picker.Controls["DirectPath"].Text="s3://sales-test/other/one.csv";
                Check(picker.ActiveMap==null && picker.Ready==null,"mapping isolated from manual direct paths");
                picker.LoadSaved(s=>new[]{s.Prefix+"dec/2026-12-17.csv"});
                picker.Display(picker.ActiveMap.Apply(raw));
                Reject(()=>picker.LoadSaved(s=>new[]{"other/2026-12-17.csv"}),"outside");
                Check(picker.Ready==null && picker.Route==null && picker.Sources.Length==0,"failed listing clears preview");
                picker.LoadSaved(s=>new[]{s.Prefix+"dec/2026-12-17.csv"});
                picker.SaveMap(null);
                Check(picker.ActiveMap==null && DailySource.Load(file).Prefix=="daily/" &&
                    File.ReadAllLines(file).Length==4,"clear mapping keeps folder preferences");
                picker.LoadSaved(s=>new string[0]);
                Check(picker.Route==null,"empty saved folder blocks preview");
                picker.ForgetFolder();
                Check(!File.Exists(file),"forget daily source");
            }
            File.WriteAllText(file,"broken");
            using(var picker=new SourcePicker(ImportMode.Daily,file)) {
                picker.Controls["DirectPath"].Text="s3://sales-test/one.csv";
                Check(picker.Route.Path=="s3://sales-test/one.csv","corrupt preference keeps direct input available");
                picker.ForgetFolder();
            }
        } finally {if(File.Exists(file)) File.Delete(file);}
    }
    static void Automation() {
        string root=Path.Combine(Path.GetTempPath(),"S3Automation-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            var source=new DailySource("sales-test","us-east-1","daily/","SaleDate");
            var plan=new AutomationPlan{Folder=root,SourceId=AutomationPlan.Identify(source),Enabled=true,Profile="synthetic-profile"};
            plan.Validate();
            string config=Path.Combine(root,"schedule.txt");
            DailySource.WriteSettings(config,plan.Lines().Take(11).ToArray());
            plan=AutomationPlan.Load(config);
            Check(plan.Enabled && !plan.UseVault && plan.Profile=="synthetic-profile" && plan.SourceId==AutomationPlan.Identify(source) &&
                plan.SourceId!=AutomationPlan.Identify(new DailySource("sales-test","us-east-1","other/","SaleDate")),
                "schedule pinned to daily source");
            plan.Profile="";
            Data noData;
            Check(LiveReport.Fetch(plan,source,DateTime.Today,new Login(),out noData)==12 && noData==null,
                "automation fetch fails safely without credentials");
            plan.UseVault=true;
            DailySource.WriteSettings(config,plan.Lines());
            plan=AutomationPlan.Load(config);
            Check(plan.UseVault && plan.Profile=="" && File.ReadAllLines(config).Length==12,"vault selection persists as a flag");
            var failure=new InvalidDataException("PRIVATE_FIXTURE");
            failure.Data["S3Code"]="AccessDenied";
            Check(AutomationPlan.AwsFailure(failure,3)==19 && AutomationPlan.AwsFailure(failure,22)==20,
                "separate list and object permission diagnostics");
            failure.Data["S3Code"]="PRIVATE_FIXTURE";
            Check(AutomationPlan.AwsFailure(failure,3)==3,"unknown SDK messages excluded");
            AutomationPlan.Record(root,DateTime.Today,true,1,12);
            Check(AutomationPlan.History(root)[0].Contains("[12] AWS environment credentials missing"),"missing environment credentials in history");
            DateTime run=new DateTime(2026,12,31,19,10,0,DateTimeKind.Utc);
            Check(plan.RefreshDate(run.AddMinutes(-1))==new DateTime(2026,12,31),
                "refresh uses current Malaysia day and offset before scheduled time");
            DateTime day=plan.DueDate(run);
            Check(day==new DateTime(2026,12,31) && plan.Output(day)==Path.Combine(root,"Sales-2026-12.xlsx") &&
                plan.Start(run.AddMinutes(-1))=="2027-01-01T03:10:00+08:00","Malaysia schedule and previous December report");
            Check(plan.DueDate(run.AddHours(23))==day && plan.DueDate(run.AddHours(49))==day.AddDays(2),
                "delayed start chooses most recent due date");
            plan.Pattern="../invalid.xlsx";
            Reject(plan.Validate,"monthly");
            plan.Pattern="Sales-{yyyy}-{MM}.xlsx";
            plan.Interval=60;
            Reject(plan.Validate,"90 minutes");
            plan.Interval=1;
            int count=0,wait=0;
            Func<bool> current=()=>true;
            Action<int> delay=ms=>wait+=ms;
            int result=plan.Execute(root,day,false,()=>{
                string[] listing=++count<3?new string[0]:new[]{"daily/2026-12-31.csv"};
                return DailyRoute.FindFile(listing,"daily/",day,true)==null?7:0;
            },current,delay);
            Check(result==0 && count==3 && wait==120000,"late file succeeds on third attempt without real delays");
            Check(plan.Execute(root,day,false,()=>++count,current,delay)==0 && count==3,"duplicate scheduled success skipped");
            Check(plan.Execute(root,day,true,()=>0,current,delay)==0,"explicit manual correction allowed");
            day=day.AddDays(1);
            count=0;
            Check(plan.Execute(root,day,false,()=>{count++;return 7;},current,delay)==10 && count==6,"late file retry limit");
            count=0;
            Check(plan.Execute(root,day,false,()=>{count++;return AutomationPlan.Locked;},current,delay)==31 &&
                count==6,"locked report stops after six attempts");
            count=0;
            Check(plan.Execute(root,day,true,()=>{count++;return AutomationPlan.Locked;},current,delay)==31 &&
                count==1,"Run now reports locks immediately");
            count=0;
            Check(plan.Execute(root,day,false,()=>{count++;return AutomationPlan.OutputFailure(new UnauthorizedAccessException(),5);},
                current,delay)==32 && count==1,"permission denial never retries");
            Check(AutomationPlan.OutputFailure(new IOException(),5)==29,"unrelated I/O errors do not count as locks");
            count=0;
            Check(plan.Execute(root,day,false,()=>{count++;return 4;},current,delay)==4 && count==1,"validation failure does not retry");
            Check(plan.Execute(root,day,false,()=>0,()=>false,delay)==2,"changed schedule prevents write");
            bool active=true;
            Check(plan.Execute(root,day,false,()=>7,()=>active,ms=>active=false)==2,"disabled waiting job stops retrying");
            Check(plan.Execute(root,day,false,()=>plan.Execute(root,day,true,()=>0,current,delay),current,delay)==8,
                "overlapping run excluded");
            Check(AutomationPlan.History(root).All(line=>!line.Contains(root) && !line.Contains(source.Bucket)),
                "history excludes workbook and source paths");
        } finally {
            foreach(string name in new[]{"schedule.txt","last-daily-success.txt","automation-history.txt"})
                File.Delete(Path.Combine(root,name));
            Directory.Delete(root);
        }
    }
    static void Routing() {
        Automation();
        Mapping();
        Preferences();
        string path=DailyRoute.DemoPath.Replace("YOUR-BUCKET","sales-test");
        Func<DateTime,DailyRoute> yesterday=run=>new DailyRoute(DailyRoute.Yesterday(run),path,
            "{MMMM} {yyyy}.xlsm","{dd}","A4:K3004","SaleDate");
        var dec=yesterday(new DateTime(2027,1,1,3,10,0));
        Check(dec.Workbook=="December 2026.xlsm" && dec.Tab=="31" &&
            dec.Path=="s3://sales-test/1/csv/daily-sales/day/year=2026/month=12/dailysales_2026-12-31_2026-12-31.csv","year rollover and full key");
        Check(yesterday(new DateTime(2028,3,1)).Date=="2028-02-29" &&
            yesterday(new DateTime(2027,3,1)).Date=="2027-02-28","leap and ordinary February");
        Check(yesterday(new DateTime(2026,12,9)).Tab=="08","zero padded tab");
        dec.Validate(Csv("SaleDate,Total\n2026-12-31,10"));
        Reject(()=>dec.Validate(Csv("SaleDate,Total\n2026-12-31,10\n2027-01-01,20")),"record 3");
        Reject(()=>dec.Validate(Csv("Date,Total\n2026-12-31,10")),"Missing date header");
        using(var picker=new SourcePicker(ImportMode.Daily,Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString()))) {
            picker.ShowBuckets(new[]{new[]{"sales-test","us-east-1"}});
            picker.ShowFiles(new[]{"day/dec/sales_2026-12-19_2026-12-19.csv","day/dec/2026-12-17.csv",
                "other/2026-12-19.csv","day/2026-12-17_2026-12-19.csv"});
            picker.SalesDay.Value=new DateTime(2026,12,19);
            picker.SelectDaily(picker.Tree.Nodes[0]);
            Check(picker.Sources.Single()=="s3://sales-test/day/dec/sales_2026-12-19_2026-12-19.csv","daily folder resolves a single nested file");
            picker.Display(Csv("SaleDate,Total\n2026-12-19,20"));
            picker.SalesDay.Value=new DateTime(2026,12,17);
            Check(picker.Ready==null && picker.Sources.Single().EndsWith("/2026-12-17.csv"),"folder date change resolves 17");
            picker.SalesDay.Value=new DateTime(2026,12,18);
            Check(picker.Route==null && picker.Sources.Length==0,"missing day clears source");
            picker.Controls["DirectPath"].Text="s3://sales-test/exact.csv";
            Check(picker.Route.Path=="s3://sales-test/exact.csv","daily direct path without discovery");
        }
        Reject(()=>DailyRoute.FindFile(new[]{"one/2026-12-19.csv","two/2026-12-19.csv"},"",new DateTime(2026,12,19)),"Multiple CSVs");
        using(var picker=new SourcePicker(ImportMode.DatedTemplate)) {
            var boxes=picker.Controls.OfType<System.Windows.Forms.TextBox>();
            boxes.Single(b=>b.Text==DailyRoute.DemoPath).Text=path;
            var calendar=picker.Controls.OfType<System.Windows.Forms.DateTimePicker>().Single();
            calendar.Value=new DateTime(2026,12,20);
            Check(picker.Sources.Single().EndsWith("2026-12-20_2026-12-20.csv"),"daily picker resolves direct path");
            picker.Display(Csv("SaleDate,Total\n2026-12-20,10"));
            calendar.Value=calendar.Value.AddDays(1);
            Check(picker.Ready==null && picker.Route.Tab=="21","date change invalidates preview");
        }
    }
    static void Run(string[] args) {
        Routing();
        var one=Csv("ID,Amount,Note\n00123,150,\"a,b\"\n00002,200,\"two\nlines\"");
        Check((string)one.Values[0,0]=="00123" && (string)one.Values[0,2]=="a,b" && one.Count==2,"CSV quoting and IDs");
        Reject(()=>Csv("A,A\n1,2"),"distinct");
        Reject(()=>Csv("A,B\n1"),"field count");
        Reject(()=>Csv("A\n"),"No sales");
        Reject(()=>Reader.Buckets(new Login{Id=new string('x',40),Secret=new string('A',20)},"ap-southeast-2"),"keys appear reversed");
        Reject(()=>Reader.Fetch("bad","ap-southeast-2",new Login{Id="short",Secret="dummy"},null,null),"20-character AWS access key ID");
        if(args.Length==0) return;
        int port=int.Parse(args[0]);
        Reject(()=>Reader.FixtureBuckets(port),"403 AccessDenied");
        Reject(()=>{
            try {Reader.FixtureBuckets(port);}
            catch(InvalidDataException e) {
                Check(AutomationPlan.AwsFailure(e,3)==16,"AWS service code survives SDK isolation");
                throw;
            }
        },"403 InvalidAccessKeyId");
        Reject(()=>Reader.FixtureBuckets(port),"403 SignatureDoesNotMatch");
        var buckets=Reader.FixtureBuckets(port);
        Check(buckets.Length==2 && buckets[1][0]=="sales-test" && buckets[1][1]=="ap-southeast-2","paginated bucket discovery and Sydney region");
        var keys=Reader.FixtureFiles(port,"sales-test","retail/");
        Check(keys.SequenceEqual(new[]{"retail/one.csv","retail/two.CSV"}),"paginated CSV listing with folder prefix");
        using(var picker=new SourcePicker()) {
            picker.ShowBuckets(buckets);
            var lists=picker.Controls.OfType<System.Windows.Forms.ComboBox>().ToArray();
            lists[0].SelectedIndex=1;
            picker.ShowFiles(keys);
            picker.Tree.Nodes[0].Nodes[0].Checked=true;
            Check(picker.RegionCode=="ap-southeast-2" && picker.Sources.Single()=="s3://sales-test/retail/one.csv","picker fills region and exact file path");
            picker.Tree.Nodes[0].Checked=true;
            Check(picker.Sources.Length==2 && picker.TrackedFolder==null,"checkbox alone keeps fixed files");
            Reject(()=>picker.Track(picker.Tree.Nodes[0].Nodes[0]),"Click a folder");
            picker.Track(picker.Tree.Nodes[0]);
            Check(picker.TrackedFolder=="s3://sales-test/retail/" && picker.Sources.Length==2,"explicit folder tracking");
            picker.Display(one);
            picker.Tree.Nodes[0].Nodes[0].Checked=false;
            Check(picker.TrackedFolder==null && picker.Sources.Length==1 && picker.Ready==null,"subset change invalidates preview");
            lists[0].SelectedIndex=0;
            Check(picker.RegionCode=="us-east-1" && picker.Sources.Length==0 && picker.Tree.Nodes.Count==0,"bucket change resets selected file");
        }
        Reject(()=>Reader.FixtureFiles(port,"other-test",""),"s3:ListBucket");
        string check="s3://sales-test/checks/";
        Reject(()=>Reader.ResolveFolder(check,(b,p)=>new string[0]),"No CSV");
        Reject(()=>Reader.ResolveFolder(check,(b,p)=>new[]{"checks-other/file.csv"}),"outside");
        Reject(()=>Reader.ResolveFolder("s3://sales-test/",(b,p)=>new string[0]),"Invalid saved folder");
        Reject(()=>Reader.ResolveFolder(check,(b,p)=>new string[1001]),"1,000");
        string[] mixed={check+"first.csv",check+"next.csv"};
        var union=Reader.FixtureMany(port,mixed,null,null);
        Check(union.DifferentColumns && union.Values[0,2]==null && (string)union.Values[1,0]=="0002"
            && (double)union.Values[1,1]==20 && (string)union.Values[1,2]=="West","merge reordered and absent columns");
        Reject(()=>Reader.FixtureMany(port,mixed.Concat(new[]{check+"last.csv"}).ToArray(),union.Numeric,union.Headers),"File 3 of 3");
        var data=Reader.LocalFixture(port,null,null);
        Check(data.Count==2 && (double)data.Values[0,1]+(double)data.Values[1,1]==350,"initial RM 350");
        var update=Reader.LocalFixture(port,data.Numeric,data.Headers);
        var again=Reader.LocalFixture(port,data.Numeric,data.Headers);
        Check(update.Count==2 && again.Count==2 && (double)again.Values[1,1]==250,"refresh twice");
        if(args.Contains("--excel")) Excel(data,update,again,port);
        else Failures(data,port,null);
        if(args.Contains("--quarter")) {
            string[] files=Reader.FixtureFiles(port,"sales-test","1/");
            Check(files.Length==92,"all 92 daily files discovered");
            string preference=Path.Combine(Path.GetTempPath(),"QuarterSource-"+Guid.NewGuid()+".txt");
            try {
                new DailySource("sales-test","us-east-1","1/","SaleDate").Save(preference);
                using(var picker=new SourcePicker(ImportMode.Daily,preference)) {
                    picker.SalesDay.Value=new DateTime(2026,12,17);
                    picker.LoadSaved(s=>Reader.FixtureFiles(port,s.Bucket,s.Prefix));
                    var selected=Reader.FixtureMany(port,picker.Sources,null,null);
                    picker.Route.Validate(selected);
                    Check(selected.Count==2668,"saved daily folder lists and reads December 17");
                    var raw=Reader.FixtureText(port,picker.Route.Path);
                    picker.Route.Validate(raw);
                    var names=raw.Headers.Reverse().ToArray();
                    var mapped=new ColumnMap(names,names,names.Select(n=>n=="Pump"?"Text":"Auto").ToArray()).Apply(raw);
                    Check(mapped.Values[0,Array.IndexOf(names,"Pump")] is string &&
                        Enumerable.Range(0,mapped.Count).Sum(i=>(decimal)(double)mapped.Values[i,Array.IndexOf(names,"RevenueMYR")])==249120.96m,
                        "December 17 mapped revenue and Pump as text");
                }
            } finally {if(File.Exists(preference)) File.Delete(preference);}
            var paths=files.Select(f=>"s3://sales-test/"+f).ToArray();
            Reject(()=>Reader.FixtureMany(port,new[]{paths[0],paths[0]},null,null),"distinct");
            Reject(()=>Reader.FixtureMany(port,new[]{paths[0],"s3://other-test"},null,null),"File 2 of 2");
            var all=Reader.FixtureMany(port,paths,null,null);
            Check(all.Count==245879 && all.Headers.Length==11,"245879 rows, 11 columns");
            Check(Enumerable.Range(0,all.Count).Select(i=>(string)all.Values[i,2]).Distinct().Count()==all.Count,"unique transactions");
            Check(Enumerable.Range(0,all.Count).Sum(i=>(decimal)(double)all.Values[i,9])==22625219.26m,"quarter total RM 22625219.26");
            using(var picker=new SourcePicker()) {
                picker.ShowBuckets(new[]{new[]{"sales-test","us-east-1"}});
                picker.ShowFiles(files);
                picker.Tree.Nodes[0].Checked=true;
                Check(picker.Sources.SequenceEqual(paths),"check all 92 files recursively");
                picker.Track(picker.Tree.Nodes[0].Nodes[0].Nodes[0].Nodes[0].Nodes[0].Nodes[0]);
                Check(picker.TrackedFolder.EndsWith("/month=10/") && picker.Sources.Length==31,"track October only");
                picker.Track(picker.Tree.Nodes[0]);
                picker.Display(all);
                Check(picker.Controls.OfType<System.Windows.Forms.DataGridView>().Single().Rows.Count==100,"combined preview sample");
            }
            if(args.Contains("--excel")) QuarterExcel(paths,all,port);
        }
    }
    static void QuarterExcel(string[] paths,Data all,int port) {
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        dynamic book=null;
        string file=Path.Combine(Path.GetTempPath(),"QuarterTest-"+Guid.NewGuid()+".xlsx");
        try {
            app.Visible=false;app.DisplayAlerts=false;
            book=app.Workbooks.Add();
            dynamic table=Sheet.CreateMany(book,paths,"us-east-1",all);
            Check(table.ListRows.Count==245879 && table.ListColumns.Count==11,"Excel full quarter table dimensions");
            book.SaveAs(file,51);book.Close(false);book=app.Workbooks.Open(file);
            dynamic sheet=book.Worksheets[1];
            table=sheet.ListObjects[Sheet.Name];
            string[] restored=Sheet.SavedPaths(sheet);
            Check(Sheet.SavedFolder(sheet)==null && restored.SequenceEqual(paths),"saved 92 paths after reopening");
            string types=sheet.Cells[1,3].Value2;
            string[] names=Sheet.Headers(table);
            var reloaded=Reader.FixtureMany(port,restored,types.Select(c=>c=='N').ToArray(),names);
            Sheet.Replace(table,reloaded);
            double revenue=app.WorksheetFunction.Sum(table.ListColumns[10].DataBodyRange);
            Check(table.ListRows.Count==245879 && Math.Abs(revenue-22625219.26)<0.005,"Excel refresh of all 92 files with exact total to cents");
            book.Close(false);
            book=app.Workbooks.Add();
            string folder="s3://sales-test/1/";
            var first=new[]{paths[0]};
            var day=Reader.FixtureMany(port,first,null,null);
            Sheet.CreateMany(book,first,"us-east-1",day,folder);
            book.SaveAs(file,51);book.Close(false);book=app.Workbooks.Open(file);
            sheet=book.Worksheets[1];
            table=sheet.ListObjects[Sheet.Name];
            string saved=Sheet.SavedFolder(sheet);
            Check(saved==folder && table.ListRows.Count==day.Count,"one-day folder report reopened");
            var current=Reader.ResolveFolder(saved,(b,p)=>Reader.FixtureFiles(port,b,p));
            Check(current.SequenceEqual(paths),"rediscovered 92 current CSVs");
            Reject(()=>Sheet.Replace(table,Reader.FixtureMany(port,new[]{first[0],"s3://sales-test/checks/last.csv"},day.Numeric,day.Headers)),"File 2 of 2");
            Reject(()=>Sheet.Replace(table,Reader.FixtureMany(port,Reader.ResolveFolder(saved,(b,p)=>new string[0]),day.Numeric,day.Headers)),"No CSV");
            Check(table.ListRows.Count==day.Count,"failed folder reads preserve original rows");
            Sheet.Replace(table,Reader.FixtureMany(port,current,day.Numeric,day.Headers));
            Check(table.ListRows.Count==245879 && Math.Abs((double)app.WorksheetFunction.Sum(table.ListColumns[10].DataBodyRange)-22625219.26)<0.005,"tracked refresh expands one day to full quarter");
            book.Close(false);
            book=app.Workbooks.Add();
            book.ActiveSheet.Name="19";
            foreach(int number in new[]{19,17,19}) {
                var date=new DateTime(2026,12,number);
                string source=DailyRoute.FindFile(paths,"s3://sales-test/1/",date);
                var route=new DailyRoute(date,source,"SaleDate");
                var rows=Reader.FixtureMany(port,new[]{source},null,null);
                route.Validate(rows);
                Template.Daily((object)book,route,rows,m=>true);
                book.SaveAs(file,51);
                book.Close(false);
                book=app.Workbooks.Open(file);
                dynamic target=book.Worksheets[route.Tab];
                int count=number==19?2666:2668;
                double expected=number==19?249591.38:249120.96;
                Check(target.UsedRange.Rows.Count==count+1 && target.Range["J1"].Value2=="RevenueMYR" &&
                    target.Range["A2"].Value2==route.Date &&
                    Math.Abs((double)app.WorksheetFunction.Sum(target.Range["J2:J"+(count+1)])-expected)<0.005,
                    "daily December "+number+" totals after reopen");
            }
        } finally {
            try {if(book!=null) book.Close(false);} finally {app.Quit();}
            if(File.Exists(file)) File.Delete(file);
        }
    }

    static void Failures(Data data,int port,object table) {
        Action refresh=()=>{
            Data result=Reader.LocalFixture(port,data.Numeric,data.Headers);
            if(table!=null) Sheet.Replace(table,result);
        };
        Reject(refresh,"Record 3, column Revenue: expected decimal, found 'N/A'");
        Reject(refresh,"403");
    }
    static void Automatic(object workbook) {
        dynamic book=workbook;
        Func<int,DailyRoute> route=d=>new DailyRoute(new DateTime(2026,12,d),"s3://sales-test/day.csv","SaleDate");
        var mapped=new ColumnMap(new[]{"ID","Total","SaleDate"},new[]{"Code","Revenue","Day"},new[]{"Text","Number","Auto"});
        var csv=Raw("Total,SaleDate,ID\n10,2026-12-16,123\n20,2026-12-16,=1+1");
        route(16).Validate(csv);
        Template.Daily(workbook,route(16),mapped.Apply(csv),m=>true);
        dynamic sixteen=book.Worksheets["16"];
        Check(sixteen.Range["A1"].Value2=="Code" && sixteen.Range["A2"].Value2=="123" &&
            sixteen.Range["A3"].HasFormula==false && sixteen.Range["B3"].Value2==20,
            "Excel writes mapped text, literal formula and number");
        var rows=Csv("SaleDate,ID,Total,Note\n2026-12-19,001,42,=1+1\n2026-12-19,002,8,ok");
        dynamic blank=book.Worksheets.Add();
        blank.Name="19";
        Template.Daily(workbook,route(19),rows,m=>true);
        Check(blank.Range["A1"].Value2=="SaleDate" && blank.Range["B2"].Value2=="001" &&
            blank.Range["D2"].Value2=="=1+1" && blank.Range["D2"].HasFormula==false &&
            blank.AutoFilterMode && book.Application.ActiveWindow.FreezePanes,"automatic 19 fills blank sheet with safe headers, IDs and filters");
        var earlier=Csv("SaleDate,Total\n2026-12-17,55");
        int before=book.Sheets.Count;
        Template.Daily(workbook,route(17),earlier,m=>false);
        Check(book.Sheets.Count==before,"cancel leaves missing sheet absent");
        Template.Daily(workbook,route(17),earlier,m=>true);
        Check(book.Worksheets["17"].Range["B2"].Value2==55 && book.Worksheets["20"].Range["B5"].Value2=="edited",
            "automatic 17 created without changing 20");
        Template.Daily(workbook,route(19),Csv("SaleDate,ID,Total,Note\n2026-12-19,001,70,new"),m=>true);
        Check(blank.Range["C2"].Value2==70 && blank.Range["C3"].Value2==null,"daily shrink");
        Template.Daily(workbook,route(19),rows,m=>true);
        Check(blank.Range["B3"].Value2=="002" && blank.AutoFilter.Range.Rows.Count==3,"daily growth and filters");
        blank.Range["B2"].Value2="edited";
        Reject(()=>Template.Daily(workbook,route(19),rows,m=>true),"have changed");
        Reject(()=>Template.Daily(workbook,new DailyRoute(new DateTime(2027,1,19),"s3://sales-test/jan.csv","SaleDate"),
            Csv("SaleDate,Total\n2027-01-19,55"),m=>true),"another reporting month");
        dynamic busy=book.Worksheets.Add();
        busy.Name="18";
        busy.Range["M9"].Formula="=1+1";
        Reject(()=>Template.Daily(workbook,route(18),Csv("SaleDate,Total\n2026-12-18,55"),m=>true),"not empty");
    }
    static void LiveExcel(object application,object workbook,object second,string root) {
        dynamic book=workbook,other=second,app=application;
        var source=new DailySource("sales-test","us-east-1","demo/","SaleDate");
        var plan=new AutomationPlan{Folder=root,SourceId=AutomationPlan.Identify(source),Enabled=true};
        var date=new DateTime(2026,12,17);
        var route=new DailyRoute(date,"","SaleDate");
        var data=Csv("SaleDate,Total\n2026-12-17,42");
        var correction=Csv("SaleDate,Total\n2026-12-17,51");
        string config=Path.Combine(root,Path.GetFileName(AutomationPlan.FileName));
        string folder=Path.Combine(root,Path.GetFileName(DailySource.DefaultFile));
        DailySource.WriteSettings(config,plan.Lines());
        DailySource.WriteSettings(folder,source.Lines());
        try {
            app.WindowState=-4140;
            app.Visible=true;
            book.Windows[1].Visible=true;
            other.Activate();
            Check(app.ActiveWorkbook.Name==other.Name,"other workbook starts active");
            using(var live=new LiveReport(application,root,()=>data)) {
                var request=System.Threading.Tasks.Task.Run(()=>plan.Execute(root,date,false,()=>{
                    var start=new System.Diagnostics.ProcessStartInfo(typeof(PilotTests).Assembly.Location,
                        "--live-offer "+plan.Version){UseShellExecute=false,CreateNoWindow=true};
                    using(var child=System.Diagnostics.Process.Start(start)) {
                        if(!child.WaitForExit(25000)) throw new TimeoutException();
                        return child.ExitCode;
                    }
                },()=>true,System.Threading.Thread.Sleep));
                for(int i=0;i<200 && !request.IsCompleted;i++) {
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(100);
                }
                Check(!File.Exists(Path.Combine(root,"last-daily-success.txt")),"unsaved live change has no disk success marker");
                Check(request.IsCompleted && request.Result==33,"scheduled live import into open report");
            }
            Check(book.Worksheets["17"].Cells[2,2].Value2==42,"live day value");
            Check(book.ActiveSheet.Name=="30","original report tab restored");
            Check(app.ActiveWorkbook.Name==other.Name,"active workbook restored");
            Check(!book.Saved && !other.Saved,"preserves unsaved changes");
            Check(LiveReport.Apply(workbook,route,data,null)==34,"skip identical live day");
            Check(LiveReport.Apply(workbook,route,correction,null)==35 &&
                LiveReport.Apply(workbook,route,correction,m=>false)==37 &&
                book.Worksheets["17"].Cells[2,2].Value2==42,"defer or cancel live correction");
            Check(LiveReport.Apply(workbook,route,correction,m=>true)==33 &&
                book.Worksheets["17"].Cells[2,2].Value2==51,"approved live correction");
            book.Worksheets["17"].Cells[2,2].Value2=999;
            Check(LiveReport.Apply(workbook,route,data,m=>true)==36 &&
                book.Worksheets["17"].Cells[2,2].Value2==999,"protect analyst edits on open day");
            book.Activate();
        } finally {app.Visible=false;File.Delete(config);File.Delete(folder);}
    }

    static void LockedExcel(object application) {
        dynamic app=application,other=null,report=null;
        string root=Path.Combine(Path.GetTempPath(),"SalesLock-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        var plan=new AutomationPlan{Folder=root,Attempts=2,Interval=1};
        var day=new DateTime(2026,12,29);
        var route=new DailyRoute(day,"","SaleDate");
        var data=Csv("SaleDate,Total\n2026-12-29,42");
        string file=plan.Output(day);
        try {
            other=app.Workbooks.Add();
            other.ActiveSheet.Range["A1"].Value2="unsaved";
            report=app.Workbooks.Add();
            report.ActiveSheet.Name="30";
            report.ActiveSheet.Range["A1"].Value2="existing";
            report.SaveAs(file,51);
            report.ActiveSheet.Range["A1"].Value2="analyst edit";
            LiveExcel(application,(object)report,(object)other,root);
            int calls=0;
            int result=plan.Execute(root,day,false,()=>{
                calls++;
                try {
                    ReportFile.CheckAvailability(file);
                    ReportFile.Write(file,route,data,()=>{});
                    return 0;
                } catch(Exception e) {return AutomationPlan.OutputFailure(e,5);}
            },()=>true,ms=>{
                if(report==null) return;
                Check(report.ActiveSheet.Range["A1"].Value2=="analyst edit" && !report.Saved,
                    "locked report remains open with unsaved edits");
                // Simulate the analyst explicitly saving and closing only the report.
                report.Save();report.Close(false);report=null;
            });
            Check(result==0 && calls==2 && AutomationPlan.History(root).Any(s=>s.Contains("[30]")),
                "lock retry succeeds while Excel stays open");
            Check(other.ActiveSheet.Range["A1"].Value2=="unsaved" && !other.Saved,"other open workbook untouched");
            report=app.Workbooks.Open(file);
            Check(report.Worksheets["29"].Range["B2"].Value2==42 &&
                report.Worksheets["30"].Range["A1"].Value2=="analyst edit","new day and analyst edits both preserved");
        } finally {
            if(report!=null) report.Close(false);
            if(other!=null) other.Close(false);
            File.Delete(file);
            File.Delete(Path.Combine(root,"last-daily-success.txt"));
            File.Delete(Path.Combine(root,"automation-history.txt"));
            Directory.Delete(root);
        }
    }
    static void Excel(Data data,Data update,Data again,int port) {
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
        dynamic book=null;
        string prefix="SalesTest-"+Guid.NewGuid()+"-";
        string file=Path.Combine(Path.GetTempPath(),prefix+"2026-12.xlsx");
        try {
            app.Visible=false;app.DisplayAlerts=false;
                LockedExcel((object)app);
            book=app.Workbooks.Add();
            dynamic table=Sheet.Create(book,"s3://sales-test/sales.csv","us-east-1",data);
            dynamic sheet=table.Parent;
            Check(app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==350,"Excel total 350");
            Check(sheet.Cells[4,1].Value2=="00123" && sheet.Cells[4,3].HasFormula==false,"Excel literal text");
            Sheet.Replace(table,update);Sheet.Replace(table,again);
            Check(table.ListRows.Count==2 && app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==400,"Excel refresh 400");
            Failures(data,port,(object)table);
            Check(table.ListRows.Count==2 && app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==400,"failed refresh preserved RM 400");
            sheet.Cells[7,1].Value2="summary";
            Reject(()=>Sheet.Replace(table,Csv("ID,Revenue,Note\n001,1,a\n002,2,b\n003,3,c\n004,4,d")),"highlighted");
            Check(sheet.Cells[7,1].Value2=="summary","blocked expansion");
            sheet.Cells[7,1].ClearContents();
            Sheet.Replace(table,Csv("ID,Revenue,Note\n001,1,a\n002,2,b\n003,3,c"));
            Sheet.Replace(table,again);
            Check(sheet.Cells[6,1].Value2==null,"shrink clears obsolete rows");
            dynamic day=book.Worksheets.Add();
            day.Name="20";
            day.Range["B4:D4"].Value2=new object[,]{{"ID","Revenue","Note"}};
            day.Range["B5:B8"].NumberFormat="@";
            day.Range["D5:D8"].NumberFormat="@";
            day.Range["C5:C8"].NumberFormat="0.00";
            day.Range["C9"].Formula="=SUM(C5:C8)";
            object area=day.Range["B4:D8"];
            var daily=Csv("ID,Revenue,Note\n001,20,=1+1\n002,30,ok");
            Template.Import(area,daily,m=>false);
            Check(day.Range["B5"].Value2==null,"cancel template import");
            day.Range["B5"].Value2="occupied";
            Reject(()=>Template.Import(area,daily,m=>true),"must be empty");
            day.Range["B5"].ClearContents();
            Reject(()=>Template.Import(area,Csv("ID,Amount,Note\n001,1,x"),m=>true),"Expected header");
            day.Protect();
            Reject(()=>Template.Import(area,daily,m=>true),"unprotected");
            day.Unprotect();
            Template.Import(area,daily,m=>m.Contains("$B$5:$D$6"));
            Check(day.Range["C9"].Value2==50 && day.Range["D5"].Value2=="=1+1" &&
                day.Range["B5"].Value2=="001","template total and literal text");
            string tableSheet=sheet.Name;
            book.SaveAs(file,51);book.Close(false);book=app.Workbooks.Open(file);
            day=book.Worksheets["20"];
            area=day.Range["B4:D8"];
            Template.Import(area,daily,m=>true);
            // A deliberately inconsistent fixture forces Excel to coerce a numeric string.
            var bad=Csv("ID,Revenue,Note\n009,10,bad");
            bad.Values[0,1]="10";
            Reject(()=>Template.Import(area,bad,m=>true),"changed imported values");
            Check(day.Range["C9"].Value2==50 && day.Range["B5"].Value2=="001" &&
                app.EnableEvents,"template rollback restores cells and events");
            Template.Import(area,Csv("ID,Revenue,Note\n003,15,new"),m=>m.Contains("$B$6:$D$6"));
            Check(day.Range["C9"].Value2==15 && day.Range["B6"].Value2==null &&
                day.Range["C6"].NumberFormat=="0.00","template replace after reopen and shrink");
            day.Range["B5"].Value2="edited";
            Reject(()=>Template.Import(area,daily,m=>true),"have changed");
            sheet=book.Worksheets[tableSheet];table=sheet.ListObjects[Sheet.Name];
            Check(sheet.Cells[1,1].Value2=="s3://sales-test/sales.csv" && sheet.Cells[1,3].Value2=="TNT","reopen settings");
            Check(app.WorksheetFunction.Sum(table.ListColumns[2].DataBodyRange)==400,"reopen totals");
            dynamic routed=book.Worksheets.Add();
            routed.Name="08";
            routed.Range["B4:C4"].Value2=new object[,]{{"SaleDate","Total"}};
            routed.Range["B5:B8"].NumberFormat="@";
            day.Activate();
            Func<DateTime,DailyRoute> route=date=>new DailyRoute(date,"s3://sales-test/{date}.csv",
                prefix+"{yyyy}-{MM}.xlsx","{dd}","B4:C8","SaleDate");
            Reject(()=>route(new DateTime(2027,1,8)).Destination((object)book),"Open and activate");
            Reject(()=>route(new DateTime(2026,12,9)).Destination((object)book),"Missing worksheet 09");
            var eight=route(new DateTime(2026,12,8));
            var dated=Csv("SaleDate,Total\n2026-12-08,42");
            eight.Validate(dated);
            Template.Import(eight.Destination((object)book),dated,m=>m.Contains("08") && m.Contains("$B$5:$C$5"));
            Check(routed.Range["C5"].Value2==42 && day.Range["B5"].Value2=="edited" &&
                book.ActiveSheet.Name=="20","date routing writes only the inactive day tab");
            Automatic((object)book);
            if(Environment.GetEnvironmentVariable("SALES_REG_TEST")=="1")
                Check(app.COMAddIns.Item("Sales.S3Excel").Connect,"Excel connected add-in");
        } finally {
            try {if(book!=null) book.Close(false);}
            finally {app.Quit();}
            if(File.Exists(file)) File.Delete(file);
        }
    }
}
